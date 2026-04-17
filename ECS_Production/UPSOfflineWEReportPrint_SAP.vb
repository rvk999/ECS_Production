Imports System
Imports System.IO

Imports System.Data
Imports System.Data.SqlClient
Imports System.Configuration
Imports System.Collections.Generic
Imports System.Text
Imports System.Xml
Imports GenCode128
Imports System.Drawing
Imports Microsoft.Reporting.WinForms
Imports System.Windows.Forms

Public Class UPSOfflineWEReportPrint_SAP


    Private shipmentcount As Integer = 0
    Private packagecount As Integer = 0
    Public strReport As String = ""
    Public CFR49MarginTop As String = "0.00"
    Public CFR49MarginBottom As String = "0.00"
    Public CFR49MarginLeft As String = "0.00"
    Public CFR49MarginRight As String = "0.00"
    Public CB_CFR49MarginTop As String = "0.00"
    Public CB_CFR49MarginBottom As String = "0.00"
    Public CB_CFR49MarginLeft As String = "0.00"
    Public CB_CFR49MarginRight As String = "0.00"
    Public shipid As String = ""
    Public constr As String = ""
    Public carrier As String = ""
    Private strFileName As String = ""
    Public strfilepath As String = "c:\PLD_Labels\Documents"
    Private reportdata As String = ""
    Private strXcarrierID As String = ""
    Private xmldoc As XmlDocument = New XmlDocument()
    Private m_streams As IList(Of Stream)

    Public Sub New()
        'strfilepath = ConfigurationManager.AppSettings.[Get]("LabelPath").ToString()

        Try
            CFR49MarginTop = ConfigurationManager.AppSettings.[Get]("CFR49MarginTop").ToString()
            CFR49MarginBottom = ConfigurationManager.AppSettings.[Get]("CFR49MarginBottom").ToString()
            CFR49MarginLeft = ConfigurationManager.AppSettings.[Get]("CFR49MarginLeft").ToString()
            CFR49MarginRight = ConfigurationManager.AppSettings.[Get]("CFR49MarginRight").ToString()
        Catch __unusedException1__ As Exception
        End Try

        Try
            CB_CFR49MarginTop = ConfigurationManager.AppSettings.[Get]("CB_CFR49MarginTop").ToString()
            CB_CFR49MarginBottom = ConfigurationManager.AppSettings.[Get]("CB_CFR49MarginBottom").ToString()
            CB_CFR49MarginLeft = ConfigurationManager.AppSettings.[Get]("CB_CFR49MarginLeft").ToString()
            CB_CFR49MarginRight = ConfigurationManager.AppSettings.[Get]("CB_CFR49MarginRight").ToString()
        Catch __unusedException1__ As Exception
        End Try
    End Sub

    Public Function shipperdeclaration(ByVal Myxml As String, ByVal trackingno As String) As String
        strFileName = trackingno & "_SD"
        strReport = "shipperdeclaration"
        Dim report As LocalReport = New LocalReport()
        report.ReportPath = String.Format("{0}", System.Web.HttpContext.Current.Server.MapPath("~")) & "\ShipperDeclaration.rdlc"
        report = BindReport(report, Myxml, trackingno)
        Export(report)
        reportdata = GetPDF_Byte(strfilepath & "\" & strFileName & ".PDF")
        Return reportdata
    End Function

    Public Function GetPDF_Byte(ByVal filename As String) As String
        Try
            Dim _ReportData As String = ""
            Dim fs As FileStream = New FileStream(filename, FileMode.Open, FileAccess.Read, FileShare.ReadWrite)
            Dim ImageData As Byte() = New Byte(fs.Length - 1) {}
            fs.Read(ImageData, 0, System.Convert.ToInt32(fs.Length))
            fs.Close()
            Return Convert.ToBase64String(ImageData)
        Catch ex As Exception
            upsLogText("Exception in byte code conversion " & ex.Message.ToString())
        End Try

        Return ""
    End Function

    Private Sub Export(ByVal report As LocalReport)
        Dim deviceInfo As String = ""

        If strReport = "shipperdeclaration" Then
            deviceInfo = "<DeviceInfo>" & "  <OutputFormat>PDF</OutputFormat>" & "  <PageWidth>8.27in</PageWidth>" & "  <PageHeight>11.69in</PageHeight>" & "  <MarginTop>0.5in</MarginTop>" & "  <MarginLeft>0.5in</MarginLeft>" & "  <MarginRight>0.5in</MarginRight>" & "  <MarginBottom>0.5in</MarginBottom>" & "</DeviceInfo>"
        ElseIf strReport = "MasterInvoice" Then
            deviceInfo = "<DeviceInfo>" & "  <OutputFormat>PDF</OutputFormat>" & "  <PageWidth>8.27in</PageWidth>" & "  <PageHeight>11.69in</PageHeight>" & "  <MarginTop>0.3in</MarginTop>" & "  <MarginLeft>0.3in</MarginLeft>" & "  <MarginRight>0.3in</MarginRight>" & "  <MarginBottom>0.3in</MarginBottom>" & "</DeviceInfo>"
        ElseIf strReport = "consolidateInvoice" Then
            deviceInfo = "<DeviceInfo>" & "  <OutputFormat>PDF</OutputFormat>" & "  <PageWidth>8.50in</PageWidth>" & "  <PageHeight>11.00in</PageHeight>" & "  <MarginTop>0.3in</MarginTop>" & "  <MarginLeft>0.3in</MarginLeft>" & "  <MarginRight>0.3in</MarginRight>" & "  <MarginBottom>0.3in</MarginBottom>" & "</DeviceInfo>"
        ElseIf strReport = "CFR99" Then
            deviceInfo = "<DeviceInfo>" & "  <OutputFormat>PDF</OutputFormat>" & "  <PageWidth>8.5in</PageWidth>" & "  <PageHeight>11.0in</PageHeight>" & "  <MarginTop>" & CFR49MarginTop & "in</MarginTop>" & "  <MarginLeft>" & CFR49MarginLeft & "in</MarginLeft>" & "  <MarginRight>" & CFR49MarginRight & "in</MarginRight>" & "  <MarginBottom>" & CFR49MarginBottom & "in</MarginBottom>" & "</DeviceInfo>"
        Else
            deviceInfo = "<DeviceInfo>" & "  <OutputFormat>PDF</OutputFormat>" & "  <PageWidth>8.5in</PageWidth>" & "  <PageHeight>11.0in</PageHeight>" & "  <MarginTop>" & CB_CFR49MarginTop & "in</MarginTop>" & "  <MarginLeft>" & CB_CFR49MarginLeft & "in</MarginLeft>" & "  <MarginRight>" & CB_CFR49MarginRight & "in</MarginRight>" & "  <MarginBottom>" & CB_CFR49MarginBottom & "in</MarginBottom>" & "</DeviceInfo>"
        End If

        Dim warnings As Warning()
        m_streams = New List(Of Stream)()
        upsLogText("memeory stream count value for Consolidation invoice " & m_streams.Count.ToString())
        report.Render("PDF", deviceInfo, AddressOf CreateStream, warnings)
        upsLogText("warings for Consolidation Invoice warning length " & warnings.Length)

        Try

            For w As Integer = 0 To warnings.Length - 1
                upsLogText("warings for Consolidation Invoice details " & warnings(w).Code & " " + warnings(w).Message)
            Next

        Catch ex As Exception
        End Try

        For Each stream As Stream In m_streams
            stream.Position = 0
            stream.Dispose()
        Next
    End Sub

    Public Sub Dispose()
        If m_streams IsNot Nothing Then

            For Each stream As Stream In m_streams
                stream.Close()
            Next

            m_streams = Nothing
        End If
    End Sub

    Private Function CreateStream(ByVal name As String, ByVal fileNameExtension As String, ByVal encoding As Encoding, ByVal mimeType As String, ByVal willSeek As Boolean) As Stream
        If System.IO.File.Exists(strfilepath & "\" & strFileName & ".PDF") Then System.IO.File.Delete(strfilepath & "\" & strFileName & ".PDF")
        Dim stream As Stream = New FileStream(strfilepath & "\" & strFileName & ".PDF", FileMode.Create)
        m_streams.Add(stream)
        Return stream
    End Function

    Public Function BindReport(ByVal report As LocalReport, ByVal Myxml As String, ByVal airwaybillno As String) As LocalReport
        Dim dataSet As DataSet = New DataSet()
        dataSet.ReadXml(New XmlTextReader(New StringReader(Myxml)))
        Dim carriername As String = ""
        Dim paymenttype As String = ""
        Dim bodyimage As String = ""

        If dataSet.Tables(0).Rows.Count > 0 Then
            carriername = dataSet.Tables("ECSShipRequest").Rows(0)("Service").ToString()
            paymenttype = dataSet.Tables("ECSShipRequest").Rows(0)("Payment").ToString()
            carrier = dataSet.Tables("ECSShipRequest").Rows(0)("Carrier").ToString()

            Try
                bodyimage = dataSet.Tables("DangerousGoodsDetail").Rows(0)("BodyImage").ToString()
            Catch ex As Exception
                bodyimage = ""
            End Try
        End If

        Dim ds3 As DataSet = HazardousInfo(report, carriername, dataSet)
        Dim rds2 As ReportDataSource = New ReportDataSource("ShipperDecHaz_DataTable1", ds3.Tables(0))
        report.DataSources.Add(rds2)
        Dim ds2 As DataSet = ShipInfo(dataSet, airwaybillno)
        Dim rds1 As ReportDataSource = New ReportDataSource("ShipperDec_DataTable1", ds2.Tables(0))
        report.DataSources.Add(rds1)

        If bodyimage.ToUpper() = "TRUE" Then

            Try
                Dim imagelogo As System.Drawing.Image = System.Drawing.Image.FromFile(String.Format("{0}\Images\", System.Web.HttpContext.Current.Server.MapPath("~")) & "\se.jpg")
                Dim bitmapBytes As Byte() = Nothing

                Using stream As System.IO.MemoryStream = New System.IO.MemoryStream()
                    imagelogo.Save(stream, System.Drawing.Imaging.ImageFormat.Jpeg)
                    bitmapBytes = stream.ToArray()
                    stream.Close()
                End Using

                Dim dsImage As DataSet = New DataSet()
                Dim dtImage As DataTable = New DataTable()
                Dim column As DataColumn = New DataColumn("Image1", GetType(Byte()))
                dtImage.Columns.Add(column)
                Dim drow As DataRow = dtImage.NewRow()
                drow("Image1") = bitmapBytes
                dtImage.Rows.Add(drow)
                dsImage.Tables.Add(dtImage)
                Dim rdsImage As ReportDataSource = New ReportDataSource("Body_Image", dsImage.Tables(0))
                report.DataSources.Add(rdsImage)
                imagelogo.Dispose()
            Catch ex As Exception
            End Try
        Else
            Dim dsImage As DataSet = New DataSet()
            Dim dtImage As DataTable = New DataTable()
            Dim column As DataColumn = New DataColumn("Image1", System.Type.[GetType]("System.String"))
            dtImage.Columns.Add(column)
            Dim drow As DataRow = dtImage.NewRow()
            drow("Image1") = ""
            dtImage.Rows.Add(drow)
            dsImage.Tables.Add(dtImage)
            Dim rdsImage As ReportDataSource = New ReportDataSource("Body_Image", dsImage.Tables(0))
            report.DataSources.Add(rdsImage)
        End If

        Return report
    End Function

    Private Function ShipInfo(ByVal dset As DataSet, ByVal airwaybillno As String) As DataSet
        Dim dsetGrid As DataSet = New DataSet()
        Dim dtOne As DataTable = New DataTable()

        Try
            Dim column As DataColumn = New DataColumn()
            column.DataType = System.Type.[GetType]("System.String")
            column.AllowDBNull = False
            column.Caption = "fcompany"
            column.ColumnName = "fcompany"
            dtOne.Columns.Add(column)
            column = New DataColumn()
            column.DataType = System.Type.[GetType]("System.String")
            column.AllowDBNull = False
            column.Caption = "fadd1"
            column.ColumnName = "fadd1"
            dtOne.Columns.Add(column)
            column = New DataColumn()
            column.DataType = System.Type.[GetType]("System.String")
            column.AllowDBNull = False
            column.Caption = "fadd2"
            column.ColumnName = "fadd2"
            dtOne.Columns.Add(column)
            column = New DataColumn()
            column.DataType = System.Type.[GetType]("System.String")
            column.AllowDBNull = False
            column.Caption = "country"
            column.ColumnName = "country"
            dtOne.Columns.Add(column)
            column = New DataColumn()
            column.DataType = System.Type.[GetType]("System.String")
            column.AllowDBNull = False
            column.Caption = "email"
            column.ColumnName = "email"
            dtOne.Columns.Add(column)
            column = New DataColumn()
            column.DataType = System.Type.[GetType]("System.String")
            column.AllowDBNull = False
            column.Caption = "phone"
            column.ColumnName = "phone"
            dtOne.Columns.Add(column)
            column = New DataColumn()
            column.DataType = System.Type.[GetType]("System.String")
            column.AllowDBNull = False
            column.Caption = "fax"
            column.ColumnName = "fax"
            dtOne.Columns.Add(column)
            column = New DataColumn()
            column.DataType = System.Type.[GetType]("System.String")
            column.AllowDBNull = False
            column.Caption = "tcompany"
            column.ColumnName = "tcompany"
            dtOne.Columns.Add(column)
            column = New DataColumn()
            column.DataType = System.Type.[GetType]("System.String")
            column.AllowDBNull = False
            column.Caption = "tadd1"
            column.ColumnName = "tadd1"
            dtOne.Columns.Add(column)
            column = New DataColumn()
            column.DataType = System.Type.[GetType]("System.String")
            column.AllowDBNull = False
            column.Caption = "tadd2"
            column.ColumnName = "tadd2"
            dtOne.Columns.Add(column)
            column = New DataColumn()
            column.DataType = System.Type.[GetType]("System.String")
            column.AllowDBNull = False
            column.Caption = "tcountry"
            column.ColumnName = "tcountry"
            dtOne.Columns.Add(column)
            column = New DataColumn()
            column.DataType = System.Type.[GetType]("System.String")
            column.AllowDBNull = False
            column.Caption = "temail"
            column.ColumnName = "temail"
            dtOne.Columns.Add(column)
            column = New DataColumn()
            column.DataType = System.Type.[GetType]("System.String")
            column.AllowDBNull = False
            column.Caption = "tphone"
            column.ColumnName = "tphone"
            dtOne.Columns.Add(column)
            column = New DataColumn()
            column.DataType = System.Type.[GetType]("System.String")
            column.AllowDBNull = False
            column.Caption = "ShipDate"
            column.ColumnName = "ShipDate"
            dtOne.Columns.Add(column)
            column = New DataColumn()
            column.DataType = System.Type.[GetType]("System.String")
            column.AllowDBNull = False
            column.Caption = "AirwayBillNo"
            column.ColumnName = "AirwayBillNo"
            dtOne.Columns.Add(column)
            column = New DataColumn()
            column.DataType = System.Type.[GetType]("System.String")
            column.AllowDBNull = False
            column.Caption = "fContact"
            column.ColumnName = "fContact"
            dtOne.Columns.Add(column)
            column = New DataColumn()
            column.DataType = System.Type.[GetType]("System.String")
            column.AllowDBNull = False
            column.Caption = "DeliveryNo"
            column.ColumnName = "DeliveryNo"
            dtOne.Columns.Add(column)
            column = New DataColumn()
            column.DataType = System.Type.[GetType]("System.String")
            column.AllowDBNull = False
            column.Caption = "ContactUser"
            column.ColumnName = "ContactUser"
            dtOne.Columns.Add(column)

            If dset.Tables("ECSShipRequest").Rows.Count > 0 Then
                Dim row As DataRow = dtOne.NewRow()
                row("fcompany") = dset.Tables("ECSShipRequest").Rows(0)("ShipFromCompanyName").ToString()
                row("fadd1") = dset.Tables("ECSShipRequest").Rows(0)("ShipFromAddressLine1").ToString()

                Try
                    row("fadd2") = dset.Tables("ECSShipRequest").Rows(0)("ShipFromAddressLine2").ToString()
                Catch ex As Exception
                    row("fadd2") = ""
                End Try

                row("country") = dset.Tables("ECSShipRequest").Rows(0)("ShipFromCity").ToString() & ", " & dset.Tables("ECSShipRequest").Rows(0)("ShipFromState").ToString() & " " & dset.Tables("ECSShipRequest").Rows(0)("ShipFromZipCode").ToString() & " " & dset.Tables("ECSShipRequest").Rows(0)("ShipFromCountry").ToString()
                row("email") = ""
                row("phone") = dset.Tables("ECSShipRequest").Rows(0)("ShipFromPhoneNumber").ToString()
                row("fax") = ""
                row("tcompany") = dset.Tables("ECSShipRequest").Rows(0)("ShipToCompanyName").ToString()
                row("tadd1") = dset.Tables("ECSShipRequest").Rows(0)("ShipToAddressLine1").ToString()
                row("tadd2") = dset.Tables("ECSShipRequest").Rows(0)("ShipToAddressLine2").ToString()
                row("tcountry") = dset.Tables("ECSShipRequest").Rows(0)("ShipToCity").ToString() & ", " & dset.Tables("ECSShipRequest").Rows(0)("ShipToState").ToString() & " " & dset.Tables("ECSShipRequest").Rows(0)("ShipToZipCode").ToString() & " " & dset.Tables("ECSShipRequest").Rows(0)("ShipToCountry").ToString()
                row("temail") = dset.Tables(0).Rows(0).ItemArray(11).ToString()
                row("tphone") = dset.Tables(0).Rows(0)("ShipToPhoneNumber").ToString()
                row("ShipDate") = dset.Tables("ECSShipRequest").Rows(0)("ShipFromCity").ToString() & " " & dset.Tables("ECSShipRequest").Rows(0)("shipFromState").ToString() & " " & dset.Tables("ECSShipRequest").Rows(0)("shipFromCountry").ToString() & " " & String.Format("{0:MM/dd/yyyy}", Convert.ToDateTime(dset.Tables("ECSShipRequest").Rows(0)("ShipDate").ToString()))
                row("AirwayBillNo") = airwaybillno
                row("fContact") = dset.Tables("ECSShipRequest").Rows(0)("ShipFromContact").ToString() & " /" & "SHIPPER"
                row("DeliveryNo") = dset.Tables("ECSShipRequest").Rows(0)("ShipmentReference").ToString()
                row("ContactUser") = dset.Tables("ECSShipRequest").Rows(0)("ShipFromContact").ToString()
                dtOne.Rows.Add(row)
                dsetGrid.Tables.Add(dtOne)
            End If

        Catch ex As Exception
        End Try

        Return dsetGrid
    End Function

    Private Function HazardousInfo(ByVal report As LocalReport, ByVal pService As String, ByVal ds1 As DataSet) As DataSet
        Dim dsetGrid As DataSet = New DataSet()
        Dim dtOne As DataTable = New DataTable()

        Try
            Dim column As DataColumn = New DataColumn()
            column.DataType = System.Type.[GetType]("System.String")
            column.AllowDBNull = True
            column.Caption = "Dotshippername"
            column.ColumnName = "Dotshippername"
            dtOne.Columns.Add(column)
            column = New DataColumn()
            column.DataType = System.Type.[GetType]("System.String")
            column.AllowDBNull = True
            column.Caption = "HazardClass"
            column.ColumnName = "HazardClass"
            dtOne.Columns.Add(column)
            column = New DataColumn()
            column.DataType = System.Type.[GetType]("System.String")
            column.AllowDBNull = True
            column.Caption = "UNNo"
            column.ColumnName = "UNNo"
            dtOne.Columns.Add(column)
            column = New DataColumn()
            column.DataType = System.Type.[GetType]("System.String")
            column.AllowDBNull = True
            column.Caption = "PackingGroup"
            column.ColumnName = "PackingGroup"
            dtOne.Columns.Add(column)
            column = New DataColumn()
            column.DataType = System.Type.[GetType]("System.String")
            column.AllowDBNull = True
            column.Caption = "Quantity"
            column.ColumnName = "Quantity"
            dtOne.Columns.Add(column)
            column = New DataColumn()
            column.DataType = System.Type.[GetType]("System.String")
            column.AllowDBNull = True
            column.Caption = "Accesbility"
            column.ColumnName = "Accesbility"
            dtOne.Columns.Add(column)
            column = New DataColumn()
            column.DataType = System.Type.[GetType]("System.String")
            column.AllowDBNull = True
            column.Caption = "CargoAircraft"
            column.ColumnName = "CargoAircraft"
            dtOne.Columns.Add(column)
            column = New DataColumn()
            column.DataType = System.Type.[GetType]("System.String")
            column.AllowDBNull = True
            column.Caption = "PassCargoAircraft"
            column.ColumnName = "PassCargoAircraft"
            dtOne.Columns.Add(column)
            column = New DataColumn()
            column.DataType = System.Type.[GetType]("System.String")
            column.AllowDBNull = True
            column.Caption = "RadioActive"
            column.ColumnName = "RadioActive"
            dtOne.Columns.Add(column)
            column = New DataColumn()
            column.DataType = System.Type.[GetType]("System.String")
            column.AllowDBNull = True
            column.Caption = "NonRadioActive"
            column.ColumnName = "NonRadioActive"
            dtOne.Columns.Add(column)
            column = New DataColumn()
            column.DataType = System.Type.[GetType]("System.String")
            column.AllowDBNull = True
            column.Caption = "Authorization"
            column.ColumnName = "Authorization"
            dtOne.Columns.Add(column)
            column = New DataColumn()
            column.DataType = System.Type.[GetType]("System.String")
            column.AllowDBNull = True
            column.Caption = "TypeOfPacking"
            column.ColumnName = "TypeOfPacking"
            dtOne.Columns.Add(column)
            column = New DataColumn()
            column.DataType = System.Type.[GetType]("System.String")
            column.AllowDBNull = True
            column.Caption = "AddHandlingInfo"
            column.ColumnName = "AddHandlingInfo"
            dtOne.Columns.Add(column)
            column = New DataColumn()
            column.DataType = System.Type.[GetType]("System.String")
            column.AllowDBNull = True
            column.Caption = "PackingInstruction"
            column.ColumnName = "PackingInstruction"
            dtOne.Columns.Add(column)

            If ds1.Tables("HazMatCertificateData").Rows.Count > 0 Then

                For i As Integer = 0 To ds1.Tables("HazMatCertificateData").Rows.Count - 1

                    If ds1.Tables("HazMatCertificateData").Rows.Count > 0 Then
                        Dim row As DataRow = dtOne.NewRow()
                        row("Dotshippername") = ds1.Tables("HazMatCertificateData").Rows(0)("DotProperShippingName").ToString()
                        row("HazardClass") = ds1.Tables("HazMatCertificateData").Rows(0)("DotHazardClassOrDivision").ToString()
                        row("UNNo") = ds1.Tables("HazMatCertificateData").Rows(0)("DotIdNumber").ToString() & "," & ds1.Tables("HazMatCertificateData").Rows(0)("DotProperShippingName").ToString() & "," & ds1.Tables("HazMatCertificateData").Rows(0)("DotHazardClassOrDivision").ToString() & "," & ds1.Tables("HazMatCertificateData").Rows(0)("PackingGroup").ToString() & "//" & ds1.Tables("HazMatCertificateData").Rows(0)("ContainerType").ToString() & "X" & ds1.Tables("HazMatCertificateData").Rows(0)("Quantity").ToString() & "//" & ds1.Tables("HazMatCertificateData").Rows(0)("PackingInstruction").ToString()
                        row("PackingGroup") = ds1.Tables("HazMatCertificateData").Rows(0)("PackingGroup").ToString()
                        row("Quantity") = ds1.Tables("HazMatCertificateData").Rows(0)("Quantity").ToString()
                        row("Accesbility") = ""
                        row("TypeOfPacking") = ds1.Tables("HazMatCertificateData").Rows(0)("ContainerType").ToString()
                        row("AddHandlingInfo") = ""
                        row("PackingInstruction") = ds1.Tables("HazMatCertificateData").Rows(0)("PackingInstruction").ToString()

                        If ds1.Tables("DangerousGoodsDetail").Rows(0)("CargoAircraftOnly").ToString() = "True" Then
                            row("CargoAircraft") = ""
                            row("PassCargoAircraft") = "XXXX" & vbLf & "XXXX"

                            Try
                                Dim imagelogo As System.Drawing.Image = System.Drawing.Image.FromFile(String.Format("{0}\Images\", System.Web.HttpContext.Current.Server.MapPath("~")) & "\p2.png")
                                Dim bitmapBytes As Byte() = Nothing

                                Using stream As System.IO.MemoryStream = New System.IO.MemoryStream()
                                    imagelogo.Save(stream, System.Drawing.Imaging.ImageFormat.Png)
                                    bitmapBytes = stream.ToArray()
                                    stream.Close()
                                End Using

                                Dim dsImage As DataSet = New DataSet()
                                Dim dtImage As DataTable = New DataTable()
                                Dim Image1 As DataColumn = New DataColumn("CargoImage1", GetType(Byte()))
                                dtImage.Columns.Add(Image1)
                                Dim drow As DataRow = dtImage.NewRow()
                                drow("CargoImage1") = bitmapBytes
                                dtImage.Rows.Add(drow)
                                dsImage.Tables.Add(dtImage)
                                Dim rdsImage As ReportDataSource = New ReportDataSource("Cargo_Image1", dsImage.Tables(0))
                                report.DataSources.Add(rdsImage)
                                imagelogo.Dispose()
                            Catch ex As Exception
                            End Try

                            Try
                                Dim imagelogo As System.Drawing.Image = System.Drawing.Image.FromFile(String.Format("{0}\Images\", System.Web.HttpContext.Current.Server.MapPath("~")) & "\p3.png")
                                Dim bitmapBytes As Byte() = Nothing

                                Using stream As System.IO.MemoryStream = New System.IO.MemoryStream()
                                    imagelogo.Save(stream, System.Drawing.Imaging.ImageFormat.Png)
                                    bitmapBytes = stream.ToArray()
                                    stream.Close()
                                End Using

                                Dim dsImage As DataSet = New DataSet()
                                Dim dtImage As DataTable = New DataTable()
                                Dim Image1 As DataColumn = New DataColumn("CargoImage2", GetType(Byte()))
                                dtImage.Columns.Add(Image1)
                                Dim drow As DataRow = dtImage.NewRow()
                                drow("CargoImage2") = bitmapBytes
                                dtImage.Rows.Add(drow)
                                dsImage.Tables.Add(dtImage)
                                Dim rdsImage As ReportDataSource = New ReportDataSource("Cargo_Image2", dsImage.Tables(0))
                                report.DataSources.Add(rdsImage)
                                imagelogo.Dispose()
                            Catch ex As Exception
                            End Try
                        ElseIf ds1.Tables("DangerousGoodsDetail").Rows(0)("PassengerAircraftOnly").ToString() = "True" Then
                            row("PassCargoAircraft") = ""
                            row("CargoAircraft") = "XXXX" & vbLf & "XXXX"

                            Try
                                Dim imagelogo As System.Drawing.Image = System.Drawing.Image.FromFile(String.Format("{0}\Images\", System.Web.HttpContext.Current.Server.MapPath("~")) & "\p1.png")
                                Dim bitmapBytes As Byte() = Nothing

                                Using stream As System.IO.MemoryStream = New System.IO.MemoryStream()
                                    imagelogo.Save(stream, System.Drawing.Imaging.ImageFormat.Png)
                                    bitmapBytes = stream.ToArray()
                                    stream.Close()
                                End Using

                                Dim dsImage As DataSet = New DataSet()
                                Dim dtImage As DataTable = New DataTable()
                                Dim Image1 As DataColumn = New DataColumn("CargoImage1", GetType(Byte()))
                                dtImage.Columns.Add(Image1)
                                Dim drow As DataRow = dtImage.NewRow()
                                drow("CargoImage1") = bitmapBytes
                                dtImage.Rows.Add(drow)
                                dsImage.Tables.Add(dtImage)
                                Dim rdsImage As ReportDataSource = New ReportDataSource("Cargo_Image1", dsImage.Tables(0))
                                report.DataSources.Add(rdsImage)
                                imagelogo.Dispose()
                            Catch ex As Exception
                            End Try

                            Try
                                Dim imagelogo As System.Drawing.Image = System.Drawing.Image.FromFile(String.Format("{0}\Images\", System.Web.HttpContext.Current.Server.MapPath("~")) & "\p4.png")
                                Dim bitmapBytes As Byte() = Nothing

                                Using stream As System.IO.MemoryStream = New System.IO.MemoryStream()
                                    imagelogo.Save(stream, System.Drawing.Imaging.ImageFormat.Png)
                                    bitmapBytes = stream.ToArray()
                                    stream.Close()
                                End Using

                                Dim dsImage As DataSet = New DataSet()
                                Dim dtImage As DataTable = New DataTable()
                                Dim Image1 As DataColumn = New DataColumn("CargoImage2", GetType(Byte()))
                                dtImage.Columns.Add(Image1)
                                Dim drow As DataRow = dtImage.NewRow()
                                drow("CargoImage2") = bitmapBytes
                                dtImage.Rows.Add(drow)
                                dsImage.Tables.Add(dtImage)
                                Dim rdsImage As ReportDataSource = New ReportDataSource("Cargo_Image2", dsImage.Tables(0))
                                report.DataSources.Add(rdsImage)
                                imagelogo.Dispose()
                            Catch ex As Exception
                            End Try
                        Else
                            row("PassCargoAircraft") = ""
                            row("CargoAircraft") = "XXXX" & vbLf & "XXXX"

                            Try
                                Dim imagelogo As System.Drawing.Image = System.Drawing.Image.FromFile(String.Format("{0}\Images\", System.Web.HttpContext.Current.Server.MapPath("~")) & "\p2.png")
                                Dim bitmapBytes As Byte() = Nothing

                                Using stream As System.IO.MemoryStream = New System.IO.MemoryStream()
                                    imagelogo.Save(stream, System.Drawing.Imaging.ImageFormat.Png)
                                    bitmapBytes = stream.ToArray()
                                    stream.Close()
                                End Using

                                Dim dsImage As DataSet = New DataSet()
                                Dim dtImage As DataTable = New DataTable()
                                Dim Image1 As DataColumn = New DataColumn("CargoImage1", GetType(Byte()))
                                dtImage.Columns.Add(Image1)
                                Dim drow As DataRow = dtImage.NewRow()
                                drow("CargoImage1") = bitmapBytes
                                dtImage.Rows.Add(drow)
                                dsImage.Tables.Add(dtImage)
                                Dim rdsImage As ReportDataSource = New ReportDataSource("Cargo_Image1", dsImage.Tables(0))
                                report.DataSources.Add(rdsImage)
                                imagelogo.Dispose()
                            Catch ex As Exception
                            End Try

                            Try
                                Dim imagelogo As System.Drawing.Image = System.Drawing.Image.FromFile(String.Format("{0}\Images\", System.Web.HttpContext.Current.Server.MapPath("~")) & "\p4.png")
                                Dim bitmapBytes As Byte() = Nothing

                                Using stream As System.IO.MemoryStream = New System.IO.MemoryStream()
                                    imagelogo.Save(stream, System.Drawing.Imaging.ImageFormat.Png)
                                    bitmapBytes = stream.ToArray()
                                    stream.Close()
                                End Using

                                Dim dsImage As DataSet = New DataSet()
                                Dim dtImage As DataTable = New DataTable()
                                Dim Image1 As DataColumn = New DataColumn("CargoImage2", GetType(Byte()))
                                dtImage.Columns.Add(Image1)
                                Dim drow As DataRow = dtImage.NewRow()
                                drow("CargoImage2") = bitmapBytes
                                dtImage.Rows.Add(drow)
                                dsImage.Tables.Add(dtImage)
                                Dim rdsImage As ReportDataSource = New ReportDataSource("Cargo_Image2", dsImage.Tables(0))
                                report.DataSources.Add(rdsImage)
                                imagelogo.Dispose()
                            Catch ex As Exception
                            End Try
                        End If

                        If ds1.Tables("DangerousGoodsDetail").Rows(0)("RadioActive").ToString() = "True" Then
                            row("RadioActive") = ""
                            row("NonRadioActive") = "XXXX"

                            Try
                                Dim imagelogo As System.Drawing.Image = System.Drawing.Image.FromFile(String.Format("{0}\Images\", System.Web.HttpContext.Current.Server.MapPath("~")) & "\p8.jpg")
                                Dim bitmapBytes As Byte() = Nothing

                                Using stream As System.IO.MemoryStream = New System.IO.MemoryStream()
                                    imagelogo.Save(stream, System.Drawing.Imaging.ImageFormat.Jpeg)
                                    bitmapBytes = stream.ToArray()
                                    stream.Close()
                                End Using

                                Dim dsImage As DataSet = New DataSet()
                                Dim dtImage As DataTable = New DataTable()
                                Dim Image1 As DataColumn = New DataColumn("RadioActive1", GetType(Byte()))
                                dtImage.Columns.Add(Image1)
                                Dim drow As DataRow = dtImage.NewRow()
                                drow("RadioActive1") = bitmapBytes
                                dtImage.Rows.Add(drow)
                                dsImage.Tables.Add(dtImage)
                                Dim rdsImage As ReportDataSource = New ReportDataSource("RadioActive_Image1", dsImage.Tables(0))
                                report.DataSources.Add(rdsImage)
                                imagelogo.Dispose()
                            Catch ex As Exception
                            End Try

                            Try
                                Dim imagelogo As System.Drawing.Image = System.Drawing.Image.FromFile(String.Format("{0}\Images\", System.Web.HttpContext.Current.Server.MapPath("~")) & "\p5.jpg")
                                Dim bitmapBytes As Byte() = Nothing

                                Using stream As System.IO.MemoryStream = New System.IO.MemoryStream()
                                    imagelogo.Save(stream, System.Drawing.Imaging.ImageFormat.Png)
                                    bitmapBytes = stream.ToArray()
                                    stream.Close()
                                End Using

                                Dim dsImage As DataSet = New DataSet()
                                Dim dtImage As DataTable = New DataTable()
                                Dim Image1 As DataColumn = New DataColumn("RadioActive2", GetType(Byte()))
                                dtImage.Columns.Add(Image1)
                                Dim drow As DataRow = dtImage.NewRow()
                                drow("RadioActive2") = bitmapBytes
                                dtImage.Rows.Add(drow)
                                dsImage.Tables.Add(dtImage)
                                Dim rdsImage As ReportDataSource = New ReportDataSource("RadioActive_Image2", dsImage.Tables(0))
                                report.DataSources.Add(rdsImage)
                                imagelogo.Dispose()
                            Catch ex As Exception
                            End Try
                        Else
                            row("RadioActive") = "XXXX"
                            row("NonRadioActive") = ""

                            Try
                                Dim imagelogo As System.Drawing.Image = System.Drawing.Image.FromFile(String.Format("{0}\Images\", System.Web.HttpContext.Current.Server.MapPath("~")) & "\p6.jpg")
                                Dim bitmapBytes As Byte() = Nothing

                                Using stream As System.IO.MemoryStream = New System.IO.MemoryStream()
                                    imagelogo.Save(stream, System.Drawing.Imaging.ImageFormat.Jpeg)
                                    bitmapBytes = stream.ToArray()
                                    stream.Close()
                                End Using

                                Dim dsImage As DataSet = New DataSet()
                                Dim dtImage As DataTable = New DataTable()
                                Dim Image1 As DataColumn = New DataColumn("RadioActive1", GetType(Byte()))
                                dtImage.Columns.Add(Image1)
                                Dim drow As DataRow = dtImage.NewRow()
                                drow("RadioActive1") = bitmapBytes
                                dtImage.Rows.Add(drow)
                                dsImage.Tables.Add(dtImage)
                                Dim rdsImage As ReportDataSource = New ReportDataSource("RadioActive_Image1", dsImage.Tables(0))
                                report.DataSources.Add(rdsImage)
                                imagelogo.Dispose()
                            Catch ex As Exception
                            End Try

                            Try
                                Dim imagelogo As System.Drawing.Image = System.Drawing.Image.FromFile(String.Format("{0}\Images\", System.Web.HttpContext.Current.Server.MapPath("~")) & "\p7.jpg")
                                Dim bitmapBytes As Byte() = Nothing

                                Using stream As System.IO.MemoryStream = New System.IO.MemoryStream()
                                    imagelogo.Save(stream, System.Drawing.Imaging.ImageFormat.Png)
                                    bitmapBytes = stream.ToArray()
                                    stream.Close()
                                End Using

                                Dim dsImage As DataSet = New DataSet()
                                Dim dtImage As DataTable = New DataTable()
                                Dim Image1 As DataColumn = New DataColumn("RadioActive2", GetType(Byte()))
                                dtImage.Columns.Add(Image1)
                                Dim drow As DataRow = dtImage.NewRow()
                                drow("RadioActive2") = bitmapBytes
                                dtImage.Rows.Add(drow)
                                dsImage.Tables.Add(dtImage)
                                Dim rdsImage As ReportDataSource = New ReportDataSource("RadioActive_Image2", dsImage.Tables(0))
                                report.DataSources.Add(rdsImage)
                                imagelogo.Dispose()
                            Catch ex As Exception
                            End Try
                        End If

                        Try
                            row("Authorization") = ds1.Tables("DangerousGoodsDetail").Rows(0)("Authorisation").ToString()
                        Catch ex As Exception
                            row("Authorization") = ""
                        End Try

                        dtOne.Rows.Add(row)
                    End If
                Next

                Dim iCount As Integer = dtOne.Rows.Count

                If iCount < 6 Then

                    For iRow As Integer = iCount To 6 - 1
                        Dim row As DataRow = dtOne.NewRow()
                        row("Dotshippername") = ""
                        row("HazardClass") = ""
                        row("UNNo") = ""
                        row("PackingGroup") = ""
                        row("Quantity") = ""
                        row("Accesbility") = ""
                        row("PassCargoAircraft") = ""
                        row("CargoAircraft") = ""
                        row("RadioActive") = ""
                        row("NonRadioActive") = ""
                        row("Authorization") = ""
                        row("TypeOfPacking") = ""
                        row("AddHandlingInfo") = ""
                        row("PackingInstruction") = ""
                        dtOne.Rows.Add(row)
                    Next
                End If

                dsetGrid.Tables.Add(dtOne)
            End If

        Catch ex As Exception
        End Try

        Return dsetGrid
    End Function

    Public Function cfr(ByVal Myxml As String, ByVal trackingno As String) As String
        strFileName = trackingno & "_cfr49"
        Dim report As LocalReport = New LocalReport()
        report.ReportPath = String.Format("{0}", System.Web.HttpContext.Current.Server.MapPath("~")) & "\UPSHazmatShippingPaper.rdlc"
        report = BindReportAdd(report, Myxml, trackingno)
        Export(report)
        reportdata = GetPDF_Byte(strfilepath & "\" & strFileName & ".PDF")
        Return reportdata
    End Function

    Public Function CFR49US(ByVal Myxml As String, ByVal trackingno As String) As String
        strReport = "CFR99"
        strFileName = trackingno & "_cfr49"
        Dim report As LocalReport = New LocalReport()
        report.ReportPath = String.Format("{0}", System.Web.HttpContext.Current.Server.MapPath("~")) & "\UPSCFR99DG.rdlc"
        'Dim objCFR99 As UPSCFR99Report1 = New UPSCFR99Report1()
        ' objCFR99.BindReport(report, Myxml, trackingno)
        Export(report)
        reportdata = GetPDF_Byte(strfilepath & "\" & strFileName & ".PDF")
        Return reportdata
    End Function

    Private Function BindReportAdd(ByVal report As LocalReport, ByVal MyXml As String, ByVal Trackingno As String) As LocalReport
        Dim dataSet As DataSet = New DataSet()
        dataSet.ReadXml(New XmlTextReader(New StringReader(MyXml)))
        Dim ds As DataSet = GetShipAddress(dataSet, Trackingno)
        Dim dsDGData As DataSet = GetDGData(dataSet)
        Dim rds1 As ReportDataSource = New ReportDataSource("GeneralDetails", ds.Tables(0))
        Dim rds2 As ReportDataSource = New ReportDataSource("GoodsDescription", dsDGData.Tables(0))
        report.DataSources.Add(rds1)
        report.DataSources.Add(rds2)

        Try
            Dim imagelogo As System.Drawing.Image = System.Drawing.Image.FromFile(String.Format("{0}\Images\", System.Web.HttpContext.Current.Server.MapPath("~")) & "\P4.png")
            Dim bitmapBytes As Byte() = Nothing

            Using stream As System.IO.MemoryStream = New System.IO.MemoryStream()
                imagelogo.Save(stream, System.Drawing.Imaging.ImageFormat.Jpeg)
                bitmapBytes = stream.ToArray()
                stream.Close()
            End Using

            Dim dsImage As DataSet = New DataSet()
            Dim dtImage As DataTable = New DataTable()
            Dim column As DataColumn = New DataColumn("Image1", GetType(Byte()))
            dtImage.Columns.Add(column)
            Dim drow As DataRow = dtImage.NewRow()
            drow("Image1") = bitmapBytes
            dtImage.Rows.Add(drow)
            dsImage.Tables.Add(dtImage)
            Dim rdsImage As ReportDataSource = New ReportDataSource("Body_Image", dsImage.Tables(0))
            report.DataSources.Add(rdsImage)
            imagelogo.Dispose()
        Catch ex As Exception
        End Try

        Return report
    End Function

    Private Function GetShipAddress(ByVal dataset As DataSet, ByVal Trackingno As String) As DataSet
        Dim shipAdd As String = ""
        Dim dsShp As DataSet = New DataSet()
        Dim dsetGrid As DataSet = New DataSet()
        Dim dtOne As DataTable = New DataTable()
        Dim column As DataColumn = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "AccountNumber"
        column.ColumnName = "AccountNumber"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "ReferenceNumber"
        column.ColumnName = "ReferenceNumber"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "TwentyFourHourNumber"
        column.ColumnName = "TwentyFourHourNumber"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "Address"
        column.ColumnName = "Address"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "ShipDate"
        column.ColumnName = "ShipDate"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "PassengerAirCraft"
        column.ColumnName = "PassengerAirCraft"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "CargoAirCraft"
        column.ColumnName = "CargoAirCraft"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "ShipToAddress"
        column.ColumnName = "ShipToAddress"
        dtOne.Columns.Add(column)
        Dim row As DataRow = dtOne.NewRow()
        Dim strtemp As String = ""
        strtemp = "      " & System.Environment.NewLine & dataset.Tables("ECSShipRequest").Rows(0)("SenderShipperNumber").ToString()
        row("AccountNumber") = strtemp

        Try
            strtemp = dataset.Tables("Packages").Rows(0)("ReferenceNumber").ToString() & "                     "
        Catch __unusedException1__ As Exception
        End Try

        row("ReferenceNumber") = "" & System.Environment.NewLine & Trackingno

        Try
            strtemp = ""
            strtemp = "" & System.Environment.NewLine & " " & dataset.Tables("DangerousGoodsDetail").Rows(0)("EmergencyResponseContactNumber").ToString() & "             " & dataset.Tables("DangerousGoodsDetail").Rows(0)("EmergencyResponseContactName").ToString()
            row("TwentyFourHourNumber") = strtemp
        Catch __unusedException1__ As Exception
        End Try

        strtemp = ""
        row("Address") = strtemp

        Try

            If dataset.Tables("ECSShipRequest").Rows(0)("ShipToAddressLine2").ToString() <> "" AndAlso dataset.Tables("ECSShipRequest").Rows(0)("ShipToAddressLine3").ToString() <> "" Then
                row("ShipToAddress") = dataset.Tables("ECSShipRequest").Rows(0)("ShipToCompanyName").ToString() & Environment.NewLine & dataset.Tables("ECSShipRequest").Rows(0)("ShipToAddressLine1").ToString() & Environment.NewLine & dataset.Tables("ECSShipRequest").Rows(0)("ShipToAddressLine2").ToString() & Environment.NewLine & dataset.Tables("ECSShipRequest").Rows(0)("ShipToAddressLine3").ToString() & Environment.NewLine & dataset.Tables("ECSShipRequest").Rows(0)("ShipToCity").ToString() & "," & dataset.Tables("ECSShipRequest").Rows(0)("ShipToState").ToString() & "," & dataset.Tables("ECSShipRequest").Rows(0)("ShipToZipCode").ToString() & "," & dataset.Tables("ECSShipRequest").Rows(0)("ShipToCountry").ToString() & Environment.NewLine
            ElseIf dataset.Tables("ECSShipRequest").Rows(0)("ShipToAddressLine2").ToString() <> "" Then
                row("ShipToAddress") = dataset.Tables("ECSShipRequest").Rows(0)("ShipToCompanyName").ToString() & Environment.NewLine & dataset.Tables("ECSShipRequest").Rows(0)("ShipToAddressLine1").ToString() & Environment.NewLine & dataset.Tables("ECSShipRequest").Rows(0)("ShipToAddressLine2").ToString() & Environment.NewLine & dataset.Tables("ECSShipRequest").Rows(0)("ShipToCity").ToString() & "," & dataset.Tables("ECSShipRequest").Rows(0)("ShipToState").ToString() & "," & dataset.Tables("ECSShipRequest").Rows(0)("ShipToZipCode").ToString() & "," & dataset.Tables("ECSShipRequest").Rows(0)("ShipToCountry").ToString() & Environment.NewLine
            ElseIf dataset.Tables("ECSShipRequest").Rows(0)("ShipToAddressLine1").ToString() <> "" Then
                row("ShipToAddress") = dataset.Tables("ECSShipRequest").Rows(0)("ShipToCompanyName").ToString() & Environment.NewLine & dataset.Tables("ECSShipRequest").Rows(0)("ShipToAddressLine1").ToString() & Environment.NewLine & dataset.Tables("ECSShipRequest").Rows(0)("ShipToCity").ToString() & "," & dataset.Tables("ECSShipRequest").Rows(0)("ShipToState").ToString() & "," & dataset.Tables("ECSShipRequest").Rows(0)("ShipToZipCode").ToString() & "," & dataset.Tables("ECSShipRequest").Rows(0)("ShipToCountry").ToString() & Environment.NewLine
            End If

        Catch __unusedException1__ As Exception
            row("ShipToAddress") = dataset.Tables("ECSShipRequest").Rows(0)("ShipToCompanyName").ToString() & Environment.NewLine & dataset.Tables("ECSShipRequest").Rows(0)("ShipToAddressLine1").ToString() & Environment.NewLine & dataset.Tables("ECSShipRequest").Rows(0)("ShipToCity").ToString() & "," & dataset.Tables("ECSShipRequest").Rows(0)("ShipToState").ToString() & "," & dataset.Tables("ECSShipRequest").Rows(0)("ShipToZipCode").ToString() & "," & dataset.Tables("ECSShipRequest").Rows(0)("ShipToCountry").ToString() & Environment.NewLine
        End Try

        If dataset.Tables("ECSShipRequest").Rows(0)("ShipToAddressLine2").ToString() <> "" AndAlso dataset.Tables("ECSShipRequest").Rows(0)("ShipToAddressLine3").ToString() <> "" Then
            row("ShipToAddress") = dataset.Tables("ECSShipRequest").Rows(0)("ShipToCompanyName").ToString() & Environment.NewLine & dataset.Tables("ECSShipRequest").Rows(0)("ShipToAddressLine1").ToString() & Environment.NewLine & dataset.Tables("ECSShipRequest").Rows(0)("ShipToAddressLine2").ToString() & Environment.NewLine & dataset.Tables("ECSShipRequest").Rows(0)("ShipToAddressLine3").ToString() & Environment.NewLine & dataset.Tables("ECSShipRequest").Rows(0)("ShipToCity").ToString() & "," & dataset.Tables("ECSShipRequest").Rows(0)("ShipToState").ToString() & "," & dataset.Tables("ECSShipRequest").Rows(0)("ShipToZipCode").ToString() & "," & dataset.Tables("ECSShipRequest").Rows(0)("ShipToCountry").ToString() & Environment.NewLine
        ElseIf dataset.Tables("ECSShipRequest").Rows(0)("ShipToAddressLine2").ToString() <> "" Then
            row("ShipToAddress") = dataset.Tables("ECSShipRequest").Rows(0)("ShipToCompanyName").ToString() & Environment.NewLine & dataset.Tables("ECSShipRequest").Rows(0)("ShipToAddressLine1").ToString() & Environment.NewLine & dataset.Tables("ECSShipRequest").Rows(0)("ShipToAddressLine2").ToString() & Environment.NewLine & dataset.Tables("ECSShipRequest").Rows(0)("ShipToCity").ToString() & "," & dataset.Tables("ECSShipRequest").Rows(0)("ShipToState").ToString() & "," & dataset.Tables("ECSShipRequest").Rows(0)("ShipToZipCode").ToString() & "," & dataset.Tables("ECSShipRequest").Rows(0)("ShipToCountry").ToString() & Environment.NewLine
        ElseIf dataset.Tables("ECSShipRequest").Rows(0)("ShipToAddressLine1").ToString() <> "" Then
            row("ShipToAddress") = dataset.Tables("ECSShipRequest").Rows(0)("ShipToCompanyName").ToString() & Environment.NewLine & dataset.Tables("ECSShipRequest").Rows(0)("ShipToAddressLine1").ToString() & Environment.NewLine & dataset.Tables("ECSShipRequest").Rows(0)("ShipToCity").ToString() & "," & dataset.Tables("ECSShipRequest").Rows(0)("ShipToState").ToString() & "," & dataset.Tables("ECSShipRequest").Rows(0)("ShipToZipCode").ToString() & "," & dataset.Tables("ECSShipRequest").Rows(0)("ShipToCountry").ToString() & Environment.NewLine
        End If

        strtemp = DateTime.Parse(dataset.Tables("ECSShipRequest").Rows(0)("ShipDate").ToString(), System.Globalization.CultureInfo.CreateSpecificCulture("en-US")).ToString("MM/dd/yyyy") & System.Environment.NewLine & "Date"
        row("ShipDate") = strtemp
        row("PassengerAirCraft") = "Page 1 of 1"
        row("CargoAirCraft") = "1 Package"
        dtOne.Rows.Add(row)
        dsetGrid.Tables.Add(dtOne)
        Return dsetGrid
    End Function

    Private Function GetDGData(ByVal dataSet As DataSet) As DataSet
        Dim Hid As String = ""
        Dim DGQuery As String = ""
        Dim LTDQuery As String = ""
        Dim LTDQty As String = ""
        Dim dsetGrid As DataSet = New DataSet()
        Dim dtOne As DataTable = New DataTable()
        Dim DGds As DataSet = New DataSet("DGData")
        Dim ltdt As DataTable = New DataTable()

        If dataSet.Tables(4).Rows.Count > 0 Then
            Dim column1 As DataColumn = New DataColumn()
            column1.DataType = System.Type.[GetType]("System.String")
            column1.AllowDBNull = False
            column1.Caption = "GoodsDescription"
            column1.ColumnName = "GoodsDescription"
            dtOne.Columns.Add(column1)
            Dim strtemp As String = ""
            Dim row As DataRow = dtOne.NewRow()

            For i As Integer = 0 To dataSet.Tables("HazMatCertificateData").Rows.Count - 1

                If dataSet.Tables("HazMatCertificateData").Rows(0)("DotIdNumber") IsNot Nothing Then
                End If

                Dim TechnicalName As String = ""

                Try
                    TechnicalName = dataSet.Tables("HazMatCertificateData").Rows(i)("TechnicalName").ToString()
                Catch __unusedException1__ As Exception
                End Try

                If TechnicalName <> "" Then
                    TechnicalName = " (" & TechnicalName & ")"
                End If

                Dim dtrow As String = ""
                dtrow = dataSet.Tables("HazMatCertificateData").Rows(i)("DotIdNumber").ToString() & ", " & dataSet.Tables("HazMatCertificateData").Rows(i)("DotProperShippingName").ToString() & TechnicalName & ", " & dataSet.Tables("HazMatCertificateData").Rows(i)("DotHazardClassOrDivision").ToString() & ", " & dataSet.Tables("HazMatCertificateData").Rows(i)("PackingGroup").ToString() & ", " & dataSet.Tables("HazMatCertificateData").Rows(i)("Quantity").ToString() & " " & dataSet.Tables("HazMatCertificateData").Rows(i)("ContainerType").ToString() & " X " & dataSet.Tables("HazMatCertificateData").Rows(i)("Quantity").ToString() & " " & dataSet.Tables("HazMatCertificateData").Rows(i)("Units").ToString() & Environment.NewLine
                strtemp = strtemp & dtrow
            Next

            row("GoodsDescription") = strtemp
            dtOne.Rows.Add(row)
            dsetGrid.Tables.Add(dtOne)
            Return dsetGrid
        End If

        Return dsetGrid
    End Function

    Public Function upsLogText(ByVal query As String) As String
        Try
            Dim strpath As String = ""
            strpath = strfilepath & "\" & "UPSLog.txt"
            strpath = String.Format(strpath, System.Web.HttpContext.Current.Server.MapPath("~"))
            Dim FILE_NAME As String = (strpath)
            Dim objWriter As System.IO.StreamWriter = New System.IO.StreamWriter(FILE_NAME, True)
            objWriter.WriteLine("Timestamp :" & DateTime.Now.ToString("MMddyyyyhhmmssFFFF") & System.Environment.NewLine & query)
            objWriter.WriteLine(System.Environment.NewLine & "************************************************************************" & System.Environment.NewLine)
            objWriter.Close()
        Catch ex As Exception
        End Try

        Return ""
    End Function

    Public Function MasterInvoice(ByVal Myxml As String, ByVal trackingno As String) As String
        Try
            strReport = "MasterInvoice"
            strFileName = trackingno & "_MasterInvoice"
            Dim report As LocalReport = New LocalReport()
            report.ReportPath = String.Format("{0}", System.Web.HttpContext.Current.Server.MapPath("~")) & "\MasterReportInvoiceModel1.rdlc"
            upsLogText("Calling report bind funtion ")
            report = MasterInvoiceBindreport(report, Myxml)
            upsLogText("Calling the export report function")
            Export(report)
            reportdata = GetPDF_Byte(strfilepath & "\" & strFileName & ".PDF")
            upsLogText("After conversion pdf to byte code")
            Return reportdata
        Catch ex As Exception
            upsLogText("Master Invoice generation exception " & ex.Message.ToString())
        End Try

        Return ""
    End Function

    Public Function MasterInvoiceBindreport(ByVal report As LocalReport, ByVal MyXml As String) As LocalReport
        Dim dataSet As DataSet = New DataSet()
        dataSet.ReadXml(New XmlTextReader(New StringReader(MyXml)))
        upsLogText("Binding From address ")
        BindReportFromAdd(dataSet, report)
        upsLogText("Binding To address ")
        BindReportToAdd(dataSet, report)
        upsLogText("Binding Invoice details ")
        BindReportInvoice(dataSet, report)
        upsLogText("Binding Sold to address ")
        BindReportSoldFromAdd(dataSet, report)
        upsLogText("Binding Summary details")
        BindReportTotalInvoice(dataSet, report)
        BindReportShipmentBarCode(dataSet, report)
        upsLogText("Binding shipment barcode image")
        Return report
    End Function

    Private Sub BindReportShipmentBarCode(ByVal dataSet As DataSet, ByVal report As LocalReport)
        Try
            Dim imagelogo As Image = Code128Rendering.MakeBarcodeImage(dataSet.Tables("WEDATA").Rows(0)("MasterShipmentNumber").ToString(), 1, False)
            Dim bitmapBytes As Byte() = Nothing

            Using stream As System.IO.MemoryStream = New System.IO.MemoryStream()
                imagelogo.Save(stream, System.Drawing.Imaging.ImageFormat.Jpeg)
                bitmapBytes = stream.ToArray()
                stream.Close()
            End Using

            Dim dsImage As DataSet = New DataSet()
            Dim dtImage As DataTable = New DataTable()
            Dim column As DataColumn = New DataColumn("ShipImg", GetType(Byte()))
            dtImage.Columns.Add(column)
            Dim drow As DataRow = dtImage.NewRow()
            drow("ShipImg") = bitmapBytes
            dtImage.Rows.Add(drow)
            dsImage.Tables.Add(dtImage)
            Dim rdsImage As ReportDataSource = New ReportDataSource("dsIMGInvoice", dsImage.Tables(0))
            report.DataSources.Add(rdsImage)
            imagelogo.Dispose()
        Catch ex As Exception
            upsLogText("Shipment Barcode image binding exception " & ex.Message.ToString())
        End Try
    End Sub

    Private Sub BindReportSoldFromAdd(ByVal dataSet As DataSet, ByVal report As LocalReport)
        Dim ds As DataSet = GetSoldFromAddress(dataSet)
        upsLogText("Invoice Sold to Address dataset count " & ds.Tables(0).Rows.Count.ToString())
        Dim rds As ReportDataSource = New ReportDataSource("DataSet1", ds.Tables(0))
        report.DataSources.Add(rds)
    End Sub

    Private Function GetSoldFromAddress(ByVal dataSet As DataSet) As DataSet
        Dim dsetGrid As DataSet = New DataSet()
        Dim dtOne As DataTable = New DataTable()
        Dim column As DataColumn = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "SoldFromCompany"
        column.ColumnName = "SoldFromCompany"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "SoldFromContact"
        column.ColumnName = "SoldFromContact"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "SoldFromAddress1"
        column.ColumnName = "SoldFromAddress1"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "SoldFromAddress2"
        column.ColumnName = "SoldFromAddress2"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "SoldFromCity"
        column.ColumnName = "SoldFromCity"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "SoldFromState"
        column.ColumnName = "SoldFromState"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "SoldFromCountry"
        column.ColumnName = "SoldFromCountry"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "SoldFromPhone"
        column.ColumnName = "SoldFromPhone"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "SoldFromFax"
        column.ColumnName = "SoldFromFax"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "SoldFromEmail"
        column.ColumnName = "SoldFromEmail"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "SoldFromZipCode"
        column.ColumnName = "SoldFromZipCode"
        dtOne.Columns.Add(column)
        Dim row As DataRow = dtOne.NewRow()
        Dim SoldToCompanyName As String = ""
        Dim SoldToContact As String = ""
        Dim SoldToAddressLine1 As String = ""
        Dim SoldToAddressLine2 As String = ""
        Dim SoldToCity As String = ""
        Dim SoldToState As String = ""
        Dim SoldToZipCode As String = ""
        Dim SoldToCountry As String = ""
        Dim SoldToPhoneNumber As String = ""
        Dim SoldToEmail As String = ""
        Dim SoldToCountryName As String = ""

        Try
            SoldToCompanyName = dataSet.Tables("ECSShipRequest").Rows(0)("SoldToCompanyName").ToString()
        Catch ex As Exception
            SoldToCompanyName = ""
        End Try

        Try
            SoldToContact = dataSet.Tables("ECSShipRequest").Rows(0)("SoldToContact").ToString()
        Catch ex As Exception
            SoldToContact = ""
        End Try

        Try
            SoldToAddressLine1 = dataSet.Tables("ECSShipRequest").Rows(0)("SoldToAddressLine1").ToString()
        Catch ex As Exception
            SoldToAddressLine1 = ""
        End Try

        Try
            SoldToAddressLine2 = dataSet.Tables("ECSShipRequest").Rows(0)("SoldToAddressLine2").ToString()
        Catch ex As Exception
            SoldToAddressLine2 = ""
        End Try

        Try
            SoldToCity = dataSet.Tables("ECSShipRequest").Rows(0)("SoldToCity").ToString()
        Catch ex As Exception
            SoldToCity = ""
        End Try

        Try
            SoldToState = dataSet.Tables("ECSShipRequest").Rows(0)("SoldToState").ToString()
        Catch ex As Exception
            SoldToState = ""
        End Try

        Try
            SoldToZipCode = dataSet.Tables("ECSShipRequest").Rows(0)("SoldToZipCode").ToString()
        Catch ex As Exception
            SoldToZipCode = ""
        End Try

        Try
            SoldToCountry = dataSet.Tables("ECSShipRequest").Rows(0)("SoldToCountry").ToString()
        Catch ex As Exception
            SoldToCountry = ""
        End Try

        Try
            SoldToPhoneNumber = dataSet.Tables("ECSShipRequest").Rows(0)("SoldToPhoneNumber").ToString()
        Catch ex As Exception
            SoldToPhoneNumber = ""
        End Try

        Try
            SoldToEmail = dataSet.Tables("ECSShipRequest").Rows(0)("SoldToEmail").ToString()
        Catch ex As Exception
            SoldToEmail = ""
        End Try

        Try
            SoldToCountryName = dataSet.Tables("ECSShipRequest").Rows(0)("SoldToCompanyName").ToString()
        Catch ex As Exception
            SoldToCountryName = ""
        End Try

        Try

            If SoldToCompanyName <> "" AndAlso SoldToContact <> "" Then
                row("SoldFromCompany") = dataSet.Tables("ECSShipRequest").Rows(0)("SoldToCompanyName").ToString()
                row("SoldFromContact") = dataSet.Tables("ECSShipRequest").Rows(0)("SoldToContact").ToString()
                row("SoldFromAddress1") = dataSet.Tables("ECSShipRequest").Rows(0)("SoldToAddressLine1").ToString()
                row("SoldFromAddress2") = dataSet.Tables("ECSShipRequest").Rows(0)("SoldToAddressLine2").ToString()
                row("SoldFromCity") = dataSet.Tables("ECSShipRequest").Rows(0)("SoldToCity").ToString()
                row("SoldFromState") = dataSet.Tables("ECSShipRequest").Rows(0)("SoldToState").ToString()

                Try
                    row("SoldFromCountry") = dataSet.Tables("ECSShipRequest").Rows(0)("SoldToCountry").ToString()
                Catch ex As Exception
                End Try

                row("SoldFromPhone") = dataSet.Tables("ECSShipRequest").Rows(0)("SoldToPhoneNumber").ToString()
                row("SoldFromFax") = ""
                row("SoldFromZipCode") = dataSet.Tables("ECSShipRequest").Rows(0)("SoldToZipCode").ToString()
            Else
                row("SoldFromCompany") = dataSet.Tables("SpecialServices").Rows(0)("ImporterCompanyName").ToString()
                row("SoldFromContact") = dataSet.Tables("SpecialServices").Rows(0)("ImporterContact").ToString()
                row("SoldFromAddress1") = dataSet.Tables("SpecialServices").Rows(0)("ImporterAddressLine1").ToString()
                row("SoldFromAddress2") = dataSet.Tables("SpecialServices").Rows(0)("ImporterAddressLine2").ToString()
                row("SoldFromCity") = dataSet.Tables("SpecialServices").Rows(0)("ImporterCity").ToString()
                row("SoldFromState") = dataSet.Tables("SpecialServices").Rows(0)("ImporterState").ToString()

                Try
                    row("SoldFromCountry") = dataSet.Tables("SpecialServices").Rows(0)("ImporterCountry").ToString()
                Catch ex As Exception
                End Try

                row("SoldFromPhone") = dataSet.Tables("SpecialServices").Rows(0)("ImporterPhNo").ToString()
                row("SoldFromFax") = ""
                row("SoldFromZipCode") = dataSet.Tables("SpecialServices").Rows(0)("ImporterPostalCode").ToString()
            End If

        Catch ex As Exception
        End Try

        dtOne.Rows.Add(row)
        dsetGrid.Tables.Add(dtOne)
        Return dsetGrid
    End Function

    Private Sub BindReportTotalInvoice(ByVal dataSet As DataSet, ByVal report As LocalReport)
        Dim ds As DataSet = GetTotalInvoice(dataSet)
        upsLogText("Invoice total details dataset count " & ds.Tables(0).Rows.Count.ToString())
        Dim rds As ReportDataSource = New ReportDataSource("IntInv_DTTotalInvoice", ds.Tables(0))
        report.DataSources.Add(rds)
    End Sub

    Private Function GetTotalInvoice(ByVal ds As DataSet) As DataSet
        Dim dsetGrid As DataSet = New DataSet()
        Dim dtOne As DataTable = New DataTable()
        Dim column As DataColumn = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "InvoiceLineTotal"
        column.ColumnName = "InvoiceLineTotal"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "DiscountRate"
        column.ColumnName = "DiscountRate"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "InvoiceSubTotal"
        column.ColumnName = "InvoiceSubTotal"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "Freight"
        column.ColumnName = "Freight"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "Insurance"
        column.ColumnName = "Insurance"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "Others"
        column.ColumnName = "Others"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "TotInvoceAmoutn"
        column.ColumnName = "TotInvoceAmoutn"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "NoofPacks"
        column.ColumnName = "NoofPacks"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "TotalWeight"
        column.ColumnName = "TotalWeight"
        dtOne.Columns.Add(column)

        If ds.Tables("CustomsItem").Rows.Count > 0 Then
            Dim InvoiceLineTotal As Double = 0.0
            Dim Freight As Double = 0.0
            Dim NoofPacks As Integer = 0
            Dim TotalWeight As Double = 0.0

            For j As Integer = 0 To ds.Tables("Child").Rows.Count - 1

                Try
                    NoofPacks = NoofPacks + Convert.ToInt32(ds.Tables("Child").Rows(j)("WEChildPackageCount").ToString())
                Catch ex As Exception
                    NoofPacks = NoofPacks + 0
                End Try

                Try
                    TotalWeight = TotalWeight + Convert.ToDouble(ds.Tables("Child").Rows(j)("WEChildTWeight").ToString())
                Catch ex As Exception
                End Try
            Next

            Try

                Try
                    NoofPacks = NoofPacks + Convert.ToInt32(ds.Tables("ECSShipRequest").Rows(0)("PackageCount").ToString())
                Catch ex As Exception
                End Try

                TotalWeight = TotalWeight + Convert.ToInt32(ds.Tables("ECSShipRequest").Rows(0)("TotalWeight").ToString())
            Catch ex As Exception
            End Try

            For i As Integer = 0 To ds.Tables("WEInvoice").Rows.Count - 1

                Try
                    InvoiceLineTotal = InvoiceLineTotal + Convert.ToDouble(ds.Tables("WEInvoice").Rows(i)("WETotalCustomsValue").ToString())
                Catch ex As Exception
                    InvoiceLineTotal = InvoiceLineTotal + 0.0
                End Try

                Try
                Catch ex As Exception
                    TotalWeight = TotalWeight + 0.0
                End Try
            Next

            Try

                If strXcarrierID = "X1001" Then
                    Freight = 0.0
                Else
                    Freight = Freight + Convert.ToDouble(ds.Tables(0).Rows(0)("Freight").ToString())
                End If

            Catch ex As Exception
                Freight = Freight + 0.0
            End Try

            Dim row As DataRow = dtOne.NewRow()
            row("InvoiceLineTotal") = InvoiceLineTotal.ToString("#0.00")
            row("DiscountRate") = "0.00"
            row("InvoiceSubTotal") = "0.00"
            row("Freight") = Freight.ToString("#0.00")
            row("Insurance") = "0.00"
            row("Others") = "0.00"

            Try
                row("TotInvoceAmoutn") = (InvoiceLineTotal + Freight).ToString("#0.00")
            Catch ex As Exception
            End Try

            row("NoofPacks") = NoofPacks
            row("TotalWeight") = TotalWeight.ToString("#0.0") & "     " & ds.Tables("ECSShipRequest").Rows(0)("TotalWeightID").ToString()
            dtOne.Rows.Add(row)
        End If

        dsetGrid.Tables.Add(dtOne)
        Return dsetGrid
    End Function

    Private Sub BindReportFromAdd(ByVal dataSet As DataSet, ByVal report As LocalReport)
        Dim ds As DataSet = GetShipFromAddress(dataSet)
        Dim rds As ReportDataSource = New ReportDataSource("IntInv_DTShipFrom", ds.Tables(0))
        upsLogText("report datasource record count " & ds.Tables(0).Rows.Count.ToString())
        report.DataSources.Add(rds)
    End Sub

    Private Function GetShipFromAddress(ByVal dataSet As DataSet) As DataSet
        Dim dsetGrid As DataSet = New DataSet()
        Dim dtOne As DataTable = New DataTable()
        Dim column As DataColumn = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "shipFromContact"
        column.ColumnName = "shipFromContact"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "shipFromCompany"
        column.ColumnName = "shipFromCompany"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "ShipFromAddress1"
        column.ColumnName = "ShipFromAddress1"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "ShipFromAddress2"
        column.ColumnName = "ShipFromAddress2"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "ShipFromCity"
        column.ColumnName = "ShipFromCity"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "ShipFromState"
        column.ColumnName = "ShipFromState"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "ShipFromCountry"
        column.ColumnName = "ShipFromCountry"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "shipFromZipCode"
        column.ColumnName = "ShipFromZipCode"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "ShipFromPhone"
        column.ColumnName = "ShipFromPhone"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "Delivery#"
        column.ColumnName = "Delivery#"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "PONo"
        column.ColumnName = "PONo"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "Carrier"
        column.ColumnName = "Carrier"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "Service"
        column.ColumnName = "Service"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "Tracking"
        column.ColumnName = "Tracking"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "NoofPackas"
        column.ColumnName = "NoofPackas"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "Freight"
        column.ColumnName = "Freight"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "TotalWeight"
        column.ColumnName = "TotalWeight"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "PackageCount"
        column.ColumnName = "PackageCount"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "ShipFromFax"
        column.ColumnName = "ShipFromFax"
        dtOne.Columns.Add(column)
        Dim row As DataRow = dtOne.NewRow()
        row("shipFromContact") = dataSet.Tables("ECSShipRequest").Rows(0)("ShipFromContact").ToString()
        row("shipFromCompany") = dataSet.Tables("ECSShipRequest").Rows(0)("ShipFromCompanyName").ToString()
        row("ShipFromAddress1") = dataSet.Tables("ECSShipRequest").Rows(0)("ShipFromAddressLine1").ToString()
        row("ShipFromAddress2") = dataSet.Tables("ECSShipRequest").Rows(0)("ShipFromAddressLine2").ToString()
        row("ShipFromCity") = dataSet.Tables("ECSShipRequest").Rows(0)("ShipFromCity").ToString()
        row("ShipFromState") = dataSet.Tables("ECSShipRequest").Rows(0)("ShipFromState").ToString()
        row("ShipFromCountry") = dataSet.Tables("ECSShipRequest").Rows(0)("ShipFromCountry").ToString()
        row("shipFromZipCode") = dataSet.Tables("ECSShipRequest").Rows(0)("ShipFromZipCode").ToString()
        row("ShipFromPhone") = dataSet.Tables("ECSShipRequest").Rows(0)("ShipFromPhoneNumber").ToString()
        row("Delivery#") = dataSet.Tables("Packages").Rows(0)("ReferenceNumber").ToString()
        row("PONo") = dataSet.Tables("ECSShipRequest").Rows(0)("PONo").ToString()
        row("Carrier") = dataSet.Tables("ECSShipRequest").Rows(0)("Carrier").ToString()
        row("Service") = dataSet.Tables("ECSShipRequest").Rows(0)("Service").ToString()
        row("Tracking") = dataSet.Tables("Packages").Rows(0)("TrackingNo").ToString()
        row("NoofPackas") = dataSet.Tables("ECSShipRequest").Rows(0)("PackageCount").ToString()
        row("Freight") = ""
        row("TotalWeight") = dataSet.Tables("ECSShipRequest").Rows(0)("TotalWeight").ToString()
        row("PackageCount") = dataSet.Tables("ECSShipRequest").Rows(0)("PackageCount").ToString()

        Try

            Try

                If dataSet.Tables("CustomsValue").Rows(0)("Currency").ToString() <> "" Then
                    row("ShipFromFax") = dataSet.Tables("CustomsValue").Rows(0)("Currency").ToString()
                Else
                    row("ShipFromFax") = dataSet.Tables("ECSShipRequest").Rows(0)("PlantCurrencyType").ToString()
                End If

            Catch ex As Exception
                row("ShipFromFax") = dataSet.Tables("ECSShipRequest").Rows(0)("PlantCurrencyType").ToString()
            End Try

        Catch ex As Exception
            row("ShipFromFax") = ""
        End Try

        dtOne.Rows.Add(row)
        dsetGrid.Tables.Add(dtOne)
        Return dsetGrid
    End Function

    Private Function GetShipToAddress(ByVal ds As DataSet) As DataSet
        Dim dsetGrid As DataSet = New DataSet()
        Dim dtOne As DataTable = New DataTable()
        Dim column As DataColumn = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "company"
        column.ColumnName = "company"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "contact"
        column.ColumnName = "contact"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "phone"
        column.ColumnName = "phone"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "add1"
        column.ColumnName = "add1"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "add2"
        column.ColumnName = "add2"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "state"
        column.ColumnName = "state"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "city"
        column.ColumnName = "city"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "fax"
        column.ColumnName = "fax"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "zipcode"
        column.ColumnName = "zipcode"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "country"
        column.ColumnName = "country"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "email"
        column.ColumnName = "email"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "trackingNo"
        column.ColumnName = "trackingNo"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "noofpacks"
        column.ColumnName = "noofpacks"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "prono"
        column.ColumnName = "prono"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "ShipDate"
        column.ColumnName = "ShipDate"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "PONO"
        column.ColumnName = "PONO"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "add3"
        column.ColumnName = "add3"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "BillToCompany"
        column.ColumnName = "BillToCompany"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "BillToContact"
        column.ColumnName = "BillToContact"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "BillTOAddr1"
        column.ColumnName = "BillTOAddr1"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "BillTOAddr2"
        column.ColumnName = "BillTOAddr2"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "BillToCity"
        column.ColumnName = "BillToCity"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "BillTOState"
        column.ColumnName = "BillTOState"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "BillToZipcode"
        column.ColumnName = "BillToZipcode"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "BillToCountry"
        column.ColumnName = "BillToCountry"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = False
        column.Caption = "BillToPhone"
        column.ColumnName = "BillToPhone"
        dtOne.Columns.Add(column)
        Dim row As DataRow = dtOne.NewRow()
        row("company") = ds.Tables("ECSShipRequest").Rows(0)("ShipToCompanyName").ToString()
        row("contact") = ds.Tables("ECSShipRequest").Rows(0)("ShipToContact").ToString()
        row("phone") = ds.Tables("ECSShipRequest").Rows(0)("ShipToPhoneNumber").ToString()
        row("add1") = ds.Tables("ECSShipRequest").Rows(0)("ShipToAddressLine1").ToString()
        row("add2") = ds.Tables("ECSShipRequest").Rows(0)("ShipToAddressLine2").ToString()
        row("state") = ds.Tables("ECSShipRequest").Rows(0)("ShipToState").ToString()
        row("city") = ds.Tables("ECSShipRequest").Rows(0)("ShipToCity").ToString()
        row("fax") = ""
        row("zipcode") = ds.Tables("ECSShipRequest").Rows(0)("ShipToZipCode").ToString()
        row("country") = ds.Tables("ECSShipRequest").Rows(0)("ShipToCountry").ToString()
        row("email") = ""
        row("trackingNo") = ""
        row("noofpacks") = ds.Tables("ECSShipRequest").Rows(0)("PackageCount").ToString()
        row("prono") = ds.Tables("WEDATA").Rows(0)("MasterShipmentNumber").ToString()
        row("ShipDate") = ds.Tables("ECSShipRequest").Rows(0)("ShipDate").ToString()
        row("PONO") = ds.Tables("WEDATA").Rows(0)("MasterTrackingNumber").ToString().Substring(10, 7)
        row("add3") = ""

        If ds.Tables("ECSShipRequest").Rows(0)("BillToCompany").ToString() <> "" Then
            row("BillToCompany") = ds.Tables("ECSShipRequest").Rows(0)("BillToCompany").ToString()
            row("BillToContact") = ds.Tables("ECSShipRequest").Rows(0)("BillToContact").ToString()
            row("BillTOAddr1") = ds.Tables("ECSShipRequest").Rows(0)("BillToAddress1").ToString()
            row("BillTOAddr2") = ds.Tables("ECSShipRequest").Rows(0)("BillToAddress2").ToString()
            row("BillToCity") = ds.Tables("ECSShipRequest").Rows(0)("BillToCity").ToString()
            row("BillTOState") = ds.Tables("ECSShipRequest").Rows(0)("BillToState").ToString()
            row("BillToZipcode") = ds.Tables("ECSShipRequest").Rows(0)("BillToZipcode").ToString()
            row("BillToCountry") = ds.Tables("ECSShipRequest").Rows(0)("BillToCountry").ToString()
            row("BillToPhone") = ds.Tables("ECSShipRequest").Rows(0)("BillToPhone").ToString()
        Else
            row("BillToCompany") = ds.Tables("ECSShipRequest").Rows(0)("ShipToCompanyName").ToString()
            row("BillToContact") = ds.Tables("ECSShipRequest").Rows(0)("ShipToContact").ToString()
            row("BillTOAddr1") = ds.Tables("ECSShipRequest").Rows(0)("ShipToAddressLine1").ToString()
            row("BillTOAddr2") = ds.Tables("ECSShipRequest").Rows(0)("ShipToAddressLine2").ToString()
            row("BillToCity") = ds.Tables("ECSShipRequest").Rows(0)("ShipToCity").ToString()
            row("BillTOState") = ds.Tables("ECSShipRequest").Rows(0)("ShipToState").ToString()
            row("BillToZipcode") = ds.Tables("ECSShipRequest").Rows(0)("ShipToZipCode").ToString()
            row("BillToCountry") = ds.Tables("ECSShipRequest").Rows(0)("ShipToCountry").ToString()
            row("BillToPhone") = ds.Tables("ECSShipRequest").Rows(0)("ShipToPhoneNumber").ToString()
        End If

        dtOne.Rows.Add(row)
        dsetGrid.Tables.Add(dtOne)
        Return dsetGrid
    End Function

    Private Sub BindReportToAdd(ByVal dataSet As DataSet, ByVal report As LocalReport)
        Dim ds As DataSet = GetShipToAddress(dataSet)
        upsLogText("Invoice ship to Address dataset count " & ds.Tables(0).Rows.Count.ToString())
        Dim rds As ReportDataSource = New ReportDataSource("IntInv_DTShipTo", ds.Tables(0))
        report.DataSources.Add(rds)
    End Sub

    Private Function GetInvoiceDetails(ByVal ds As DataSet) As DataSet
        Dim dsetGrid As DataSet = New DataSet()
        Dim dtOne As DataTable = New DataTable()
        Dim column As DataColumn = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "ID"
        column.ColumnName = "ID"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "HANDLINGID"
        column.ColumnName = "HANDLINGID"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "ITEMNO"
        column.ColumnName = "ITEMNO"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "DESCRIPTION"
        column.ColumnName = "DESCRIPTION"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "QTY"
        column.ColumnName = "QTY"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "ORGCOUNTRY"
        column.ColumnName = "ORGCOUNTRY"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "UOM"
        column.ColumnName = "UOM"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "DECLAREVALUE"
        column.ColumnName = "DECLAREVALUE"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "LICENCE"
        column.ColumnName = "LICENCE"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "EXPDATE"
        column.ColumnName = "EXPDATE"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "ECCNO"
        column.ColumnName = "ECCNO"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "WEIGHT"
        column.ColumnName = "WEIGHT"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "TOTAL"
        column.ColumnName = "TOTAL"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "InvNum"
        column.ColumnName = "InvNum"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "ShipFromTaxId"
        column.ColumnName = "ShipFromTaxId"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "PON"
        column.ColumnName = "PON"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "ShipToTaxId"
        column.ColumnName = "ShipToTaxId"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "TOS"
        column.ColumnName = "TOS"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "SoldToTaxid"
        column.ColumnName = "SoldToTaxid"
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "RFE"
        column.ColumnName = "RFE"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "DPP"
        column.ColumnName = "DPP"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "DR"
        column.ColumnName = "DR"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "FI"
        column.ColumnName = "FI"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "Insurance"
        column.ColumnName = "Insurance"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "COO"
        column.ColumnName = "COO"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "Others"
        column.ColumnName = "Others"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "ITN"
        column.ColumnName = "ITN"
        dtOne.Columns.Add(column)

        For i As Integer = 0 To ds.Tables("WEInvoice").Rows.Count - 1
            Dim row As DataRow = dtOne.NewRow()
            row("PON") = ds.Tables("ECSShipRequest").Rows(0)("PONo").ToString()
            row("InvNum") = ds.Tables("ECSShipRequest").Rows(0)("InvoiceNo").ToString()
            row("QTY") = ds.Tables("WEInvoice").Rows(i)("WEQuantity").ToString()
            row("DESCRIPTION") = ds.Tables("WEInvoice").Rows(i)("WEDescription").ToString()
            Dim wecoo As String = ""

            Try
                wecoo = ds.Tables("WEInvoice").Rows(i)("WECOO").ToString()
            Catch ex As Exception
                wecoo = ds.Tables("ECSShipRequest").Rows(0)("ShipFromCountry").ToString()
            End Try

            row("ORGCOUNTRY") = wecoo
            Dim dbldeclval As Double = 0.0, dbltotal As Double = 0.0

            If ds.Tables("WEInvoice").Rows(i)("WEUnitValue").ToString() <> "" Then
                dbldeclval = Double.Parse(ds.Tables("WEInvoice").Rows(i)("WEUnitValue").ToString())
            End If

            row("DECLAREVALUE") = dbldeclval.ToString("#0.00")

            If ds.Tables("WEInvoice").Rows(i)("WETotalCustomsValue").ToString() <> "" Then
                dbltotal = Double.Parse(ds.Tables("WEInvoice").Rows(i)("WETotalCustomsValue").ToString())
            End If

            row("TOTAL") = dbltotal.ToString("#0.00")

            Try
                row("Insurance") = ds.Tables("WEInvoice").Rows(i)("HarmCode").ToString()
            Catch ex As Exception
                row("Insurance") = ""
            End Try

            row("UOM") = ds.Tables("WEInvoice").Rows(i)("WEUOM").ToString()
            row("TOS") = ds.Tables("SpecialServices").Rows(0)("TOS").ToString()
            row("ITEMNO") = ds.Tables("WEInvoice").Rows(i)("WEItemNo").ToString()
            dtOne.Rows.Add(row)
        Next

        dsetGrid.Tables.Add(dtOne)
        Return dsetGrid
    End Function

    Private Sub BindReportInvoice(ByVal dataSet As DataSet, ByVal report As LocalReport)
        Dim ds As DataSet = GetInvoiceDetails(dataSet)
        Dim rds As ReportDataSource = New ReportDataSource("IntInv_DTExportInvoice", ds.Tables(0))
        report.DataSources.Add(rds)
    End Sub

    Public Function ConsolidateInvoice(ByVal Myxml As String, ByVal trackingno As String) As String
        upsLogText("1")

        Try
            strReport = "consolidateInvoice"
            strFileName = trackingno & "_consolidateinv"
            Dim report As LocalReport = New LocalReport()
            report.ReportPath = Application.StartupPath & "\ConsolidateInvoice.rdlc"
            report = ConsolidateInvoiceBindreport(report, Myxml)
            Export(report)
            reportdata = GetPDF_Byte(strfilepath & "\" & strFileName & ".PDF")
            Return reportdata
        Catch ex As Exception
        End Try

        Return ""
    End Function

    Private Function ConsolidateInvoiceBindreport(ByVal report As LocalReport, ByVal MyXml As String) As LocalReport
        xmldoc.LoadXml(MyXml)
        Dim dataSet As DataSet = New DataSet()
        dataSet.ReadXml(New XmlTextReader(New StringReader(MyXml)))
        Worldeaseshipmentdetails(dataSet, report)
        MastershipmentDetails(dataSet, report)
        Return report
    End Function

    Private Sub MastershipmentDetails(ByVal dataSet As DataSet, ByVal report As LocalReport)
        Dim dsetGrid As DataSet = New DataSet()
        Dim dtOne As DataTable = New DataTable()
        Dim column As DataColumn = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "ClearenceCountryandService"
        column.ColumnName = "ClearenceCountryandService"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "ClearencePortandPaymentType"
        column.ColumnName = "ClearencePortandPaymentType"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "ShipperAccountNumber"
        column.ColumnName = "ShipperAccountNumber"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "TotalPackagesandTotalShipments"
        column.ColumnName = "TotalPackagesandTotalShipments"
        dtOne.Columns.Add(column)
        Dim row As DataRow = dtOne.NewRow()
        row("ClearenceCountryandService") = "CLEARANCE COUNTRY: " & dataSet.Tables("SpecialServices").Rows(0)("ImporterCountry").ToString() & Environment.NewLine & Environment.NewLine & "SERVICE LEVEL: " & serviceCode(dataSet.Tables("ECSShipRequest").Rows(0)("ServiceCode").ToString())
        row("ClearencePortandPaymentType") = "CLEARANCE PORT: " & dataSet.Tables("SpecialServices").Rows(0)("PortCode").ToString() & Environment.NewLine & Environment.NewLine & "PAYMENT TYPE: " & paymentcode(dataSet.Tables("ECSShipRequest").Rows(0)("Payment").ToString())
        row("ShipperAccountNumber") = "IMPORT ACCOUNT NO: " & dataSet.Tables("DutiesPaymentType").Rows(0)("DutiesAccountNumber").ToString() & Environment.NewLine & Environment.NewLine & "SHIPPER NO: " & dataSet.Tables("ECSShipRequest").Rows(0)("SenderShipperNumber").ToString()
        row("TotalPackagesandTotalShipments") = "TOTAL PACKAGES: " & packagecount.ToString() & Environment.NewLine & Environment.NewLine & "TOTAL SHIPMENTS: " & shipmentcount.ToString()
        dtOne.Rows.Add(row)
        dsetGrid.Tables.Add(dtOne)
        Dim rds As ReportDataSource = New ReportDataSource("MasterShipmentDetails", dsetGrid.Tables(0))
        report.DataSources.Add(rds)
    End Sub

    Private Function paymentcode(ByVal payment As String) As String
        Select Case payment
            Case "SENDER"
                Return "P/P"
            Case "Shipping Duty & Tax"
                Return "F/D"
            Case "F/D"
                Return "F/D"
            Case "Free On Board"
                Return "FOB"
            Case "THIRD_PARTY"
                Return "T/P"
            Case "Freight Collect"
                Return "F/C"
            Case "Delivery Duty Paid"
                Return "SDV"
            Case "T/P"
                Return "T/P"
            Case "SDV"
                Return "SDV"
            Case "P/P"
                Return "P/P"
        End Select

        Return ""
    End Function

    Private Function serviceCode(ByVal servicecodes As String) As String
        Select Case servicecodes
            Case "11"
                Return "STD"
            Case "54"
                Return "EP"
            Case "65"
                Return "SV"
            Case "07"
                Return "ES"
            Case "08"
                Return "EX"
        End Select

        Return ""
    End Function

    Private Sub Worldeaseshipmentdetails(ByVal dataSet As DataSet, ByVal report As LocalReport)
        Dim dsetGrid As DataSet = New DataSet()
        Dim dtOne As DataTable = New DataTable()
        Dim column As DataColumn = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "ShipToAddress"
        column.ColumnName = "ShipToAddress"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "ComodityDetails"
        column.ColumnName = "ComodityDetails"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "CustomsDetails"
        column.ColumnName = "CustomsDetails"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "TrackingNumberDetails"
        column.ColumnName = "TrackingNumberDetails"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "ConsigneeDetails"
        column.ColumnName = "ConsigneeDetails"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "InvoiceNumber"
        column.ColumnName = "InvoiceNumber"
        dtOne.Columns.Add(column)
        column = New DataColumn()
        column.DataType = System.Type.[GetType]("System.String")
        column.AllowDBNull = True
        column.Caption = "packagescount"
        column.ColumnName = "packagescount"
        dtOne.Columns.Add(column)
        column = New DataColumn("Barcode", GetType(Byte()))
        dtOne.Columns.Add(column)
        Dim shipmeCurrency As String = ""

        Try

            Try

                If dataSet.Tables("CustomsValue").Rows(0)("Currency").ToString() <> "" Then
                    shipmeCurrency = dataSet.Tables("CustomsValue").Rows(0)("Currency").ToString()
                Else
                    shipmeCurrency = dataSet.Tables("ECSShipRequest").Rows(0)("PlantCurrencyType").ToString()
                End If

            Catch ex As Exception
                shipmeCurrency = dataSet.Tables("ECSShipRequest").Rows(0)("PlantCurrencyType").ToString()
            End Try

        Catch ex As Exception
            shipmeCurrency = ""
        End Try

        Dim Description As String = ""

        Try
            Description = dataSet.Tables("ECSShipRequest").Rows(0)("Description").ToString().ToUpper()
        Catch ex As Exception
            Description = "MEMORY"
        End Try

        Dim ConsigneeTaxID As String = ""

        Try
            ConsigneeTaxID = dataSet.Tables("ECSShipRequest").Rows(0)("ShipToTaxId").ToString().ToUpper()
        Catch ex As Exception
        End Try

        shipmentcount = Convert.ToInt32(xmldoc.DocumentElement.GetElementsByTagName("Child").Count) + 1
        Dim row As DataRow = dtOne.NewRow()
        row("ConsigneeDetails") = "consignee 1 of " & shipmentcount.ToString() & Environment.NewLine & serviceCode(dataSet.Tables("ECSShipRequest").Rows(0)("ServiceCode").ToString())
        row("InvoiceNumber") = "Invoice No: " & dataSet.Tables("WEDATA").Rows(0)("MasterTrackingNumber").ToString().Substring(10, 7) & Environment.NewLine & "General Description of Goods: " & Description
        row("packagescount") = "No. of Packages: " & dataSet.Tables("ECSShipRequest").Rows(0)("PackageCount").ToString()
        row("ShipToAddress") = "Tax IDIVAT No: " & ConsigneeTaxID & Environment.NewLine & Environment.NewLine & "Contact Name: " & dataSet.Tables("ECSShipRequest").Rows(0)("ShipToContact").ToString() & Environment.NewLine & Environment.NewLine & Environment.NewLine & dataSet.Tables("ECSShipRequest").Rows(0)("ShipToCompanyName").ToString() & Environment.NewLine & dataSet.Tables("ECSShipRequest").Rows(0)("ShipToAddressLine1").ToString().ToUpper() & Environment.NewLine & dataSet.Tables("ECSShipRequest").Rows(0)("ShipToCity").ToString().ToUpper() & "," & dataSet.Tables("ECSShipRequest").Rows(0)("ShipToState").ToString() & "," & dataSet.Tables("ECSShipRequest").Rows(0)("ShipToZipCode").ToString() & Environment.NewLine & dataSet.Tables("ECSShipRequest").Rows(0)("ShipToCountryName").ToString().ToUpper() & Environment.NewLine & "Phone: " & dataSet.Tables("ECSShipRequest").Rows(0)("ShipToPhoneNumber").ToString().ToUpper() & Environment.NewLine
        Dim mastercomoditydescription As String = dataSet.Tables("CustomsItem").Rows(0)("Description").ToString()
        row("ComodityDetails") = "Associated Commodities:" & Environment.NewLine & Environment.NewLine & mastercomoditydescription & Environment.NewLine & Environment.NewLine & Environment.NewLine & Environment.NewLine & "Currency: " & shipmeCurrency & "  Total Shipment Value:"
        row("CustomsDetails") = "Unit Value        Total Value" & Environment.NewLine & Environment.NewLine & "0.00" & "                            " & "0.00" & Environment.NewLine & Environment.NewLine & Environment.NewLine & Environment.NewLine & "                            " & "0.00"
        row("TrackingNumberDetails") = "Ship ID: " & dataSet.Tables("WEDATA").Rows(0)("MasterShipmentNumber").ToString() & Environment.NewLine & Environment.NewLine & "Tracking #                            Wt" & Environment.NewLine & Environment.NewLine & dataSet.Tables("WEDATA").Rows(0)("MasterTrackingNumber").ToString() & "          " & dataSet.Tables("Packages").Rows(0)("Weight").ToString() & Environment.NewLine & Environment.NewLine & "Total Ship Wt:  " & dataSet.Tables("Packages").Rows(0)("Weight").ToString() & "  " & dataSet.Tables("ECSShipRequest").Rows(0)("TotalWeightID").ToString()

        Try
            Dim imagelogo As System.Drawing.Image = System.Drawing.Image.FromFile(strfilepath & dataSet.Tables("WEDATA").Rows(0)("MasterTrackingNumber").ToString() & ".png")
            Dim bitmapBytes As Byte() = Nothing

            Using stream As System.IO.MemoryStream = New System.IO.MemoryStream()
                imagelogo.Save(stream, System.Drawing.Imaging.ImageFormat.Png)
                bitmapBytes = stream.ToArray()
                stream.Close()
            End Using

            row("Barcode") = bitmapBytes
        Catch ex As Exception
        End Try

        dtOne.Rows.Add(row)

        Try
            Dim childcount As Integer = 2
            Dim xnRep As XmlNodeList = xmldoc.DocumentElement.GetElementsByTagName("Child")
            Dim strDest As String() = New String(xmldoc.DocumentElement.GetElementsByTagName("Child").Count - 1) {}

            For j As Integer = 0 To xnRep.Count - 1
                strDest(j) = xnRep(j).InnerXml
            Next

            Dim childdescription As String = ""
            Dim invoiceamount As String = ""
            Dim childtrackingno As String = ""
            Dim childshipmentID As String = ""
            Dim invno As String = ""

            For i As Integer = 0 To strDest.Length - 1
                Dim childxml As String = "<Childrequest>"
                childxml = childxml & strDest(i)
                childxml = childxml & "</Childrequest>"
                Dim childpack As XmlDocument = New XmlDocument()
                childpack.LoadXml(childxml)
                packagecount = xmldoc.DocumentElement.GetElementsByTagName("Packages").Count + xmldoc.DocumentElement.GetElementsByTagName("ChildPack").Count
                Dim childpackcount As XmlNodeList = childpack.DocumentElement.GetElementsByTagName("ChildPack")
                Dim childpackages As String() = New String(childpack.DocumentElement.GetElementsByTagName("ChildPack").Count - 1) {}

                For k As Integer = 0 To childpackcount.Count - 1
                    childpackages(k) = childpackcount(k).InnerXml
                Next

                Dim totalinvamt As Double = 0.0
                Dim totalweght As Double = 0.0

                For m As Integer = 0 To childpackages.Length - 1
                    Dim childxml1 As String = "<Childrequest1>"
                    childxml1 = childxml1 & childpackages(m)
                    childxml1 = childxml1 & "</Childrequest1>"
                    Dim childinvoice As XmlDocument = New XmlDocument()
                    childinvoice.LoadXml(childxml1)
                    Dim childinvoicecount As XmlNodeList = childinvoice.DocumentElement.GetElementsByTagName("WEInvoice")
                    Dim childinvoicepackages As String() = New String(childpack.DocumentElement.GetElementsByTagName("WEInvoice").Count - 1) {}
                    childtrackingno = childtrackingno & childpack.GetElementsByTagName("WEChildTrackingNumber")(m).InnerText & "          " & childpack.GetElementsByTagName("WEChildWeight")(m).InnerText & Environment.NewLine
                    totalweght = totalweght + Convert.ToDouble(childpack.GetElementsByTagName("WEChildWeight")(m).InnerText)
                    Dim packageinvtotal As Double = 0.0
                    childshipmentID = childpack.GetElementsByTagName("WEChildShipmentID")(0).InnerText
                    invno = childpack.GetElementsByTagName("WEChildTrackingNumber")(0).InnerText.Substring(10, 7)

                    For l As Integer = 0 To childinvoicecount.Count - 1
                        childinvoicepackages(l) = childinvoicecount(l).InnerXml
                        Dim weinvoice As String = "<WEInvoice>"
                        weinvoice = weinvoice & childinvoicepackages(l)
                        weinvoice = weinvoice & "</WEInvoice>"
                        childinvoice.LoadXml(weinvoice)
                        childdescription = childdescription & childinvoice.GetElementsByTagName("WEDescription")(0).InnerText & Environment.NewLine
                        invoiceamount = invoiceamount & childinvoice.GetElementsByTagName("WETotalCustomsValue")(0).InnerText & Environment.NewLine
                        packageinvtotal = packageinvtotal + Convert.ToDouble(childinvoice.GetElementsByTagName("WETotalCustomsValue")(0).InnerText)
                    Next

                    totalinvamt = totalinvamt + packageinvtotal
                    childdescription = childdescription & Environment.NewLine & Environment.NewLine

                    Try

                        If packageinvtotal > 0 Then
                            invoiceamount = invoiceamount & "                            " & packageinvtotal & Environment.NewLine & Environment.NewLine
                        Else
                            invoiceamount = invoiceamount & "                            " & "" & Environment.NewLine & Environment.NewLine
                        End If

                    Catch ex As Exception
                        invoiceamount = invoiceamount & "                            " & packageinvtotal & Environment.NewLine & Environment.NewLine
                    End Try

                    childtrackingno = childtrackingno & Environment.NewLine & Environment.NewLine
                Next

                childdescription = childdescription & "Currency: " & shipmeCurrency & "  Total Shipment Value:"
                invoiceamount = invoiceamount & "                            " & totalinvamt.ToString()
                Dim GeneralDescription As String = ""

                Try
                    GeneralDescription = dataSet.Tables("Child").Rows(i)("Description").ToString().ToUpper()
                Catch ex As Exception
                    GeneralDescription = Description
                End Try

                Dim ChildConsigneeTaxID As String = ""

                Try
                    ChildConsigneeTaxID = dataSet.Tables("Child").Rows(i)("ChildShipToTaxId").ToString().ToUpper()
                Catch ex As Exception
                End Try

                Dim row1 As DataRow = dtOne.NewRow()
                row1("ConsigneeDetails") = "consignee " & childcount.ToString() & " of " & shipmentcount
                row1("InvoiceNumber") = "Invoice No: " & invno & Environment.NewLine & "General Description of Goods: " & GeneralDescription
                row1("packagescount") = "No. of Packages: " & dataSet.Tables("Child").Rows(i)("WEChildPackageCount").ToString()
                row1("ShipToAddress") = "Tax IDIVAT No: " & ChildConsigneeTaxID & Environment.NewLine & Environment.NewLine & "Contact Name: " & dataSet.Tables("Child").Rows(i)("ChildShipToContact").ToString() & Environment.NewLine & Environment.NewLine & Environment.NewLine & dataSet.Tables("Child").Rows(i)("ChildShipToCompanyName").ToString() & Environment.NewLine & dataSet.Tables("Child").Rows(i)("ChildShipToAddressLine1").ToString().ToUpper() & Environment.NewLine & dataSet.Tables("Child").Rows(i)("ChildShipToCity").ToString().ToUpper() & "," & dataSet.Tables("Child").Rows(i)("ChildShipToState").ToString() & "," & dataSet.Tables("Child").Rows(i)("ChildShipToZipCode").ToString() & Environment.NewLine & dataSet.Tables("Child").Rows(i)("ChildShipToCountryName").ToString().ToUpper() & Environment.NewLine & "Phone: " & dataSet.Tables("Child").Rows(i)("ChildShipToPhoneNumber").ToString().ToUpper() & Environment.NewLine
                row1("ComodityDetails") = "Associated Commodities:" & Environment.NewLine & Environment.NewLine & childdescription
                row1("CustomsDetails") = "Unit Value        Total Value" & Environment.NewLine & Environment.NewLine & invoiceamount
                row1("TrackingNumberDetails") = "Ship ID: " & childshipmentID & Environment.NewLine & Environment.NewLine & "Tracking #                            Wt" & Environment.NewLine & childtrackingno & Environment.NewLine & "Total Ship Wt:  " & totalweght & " " & dataSet.Tables("ECSShipRequest").Rows(0)("TotalWeightID").ToString()

                Try
                    Dim imagelogo As System.Drawing.Image = System.Drawing.Image.FromFile(strfilepath & childpack.GetElementsByTagName("WEChildTrackingNumber")(0).InnerText & ".png")
                    Dim bitmapBytes As Byte() = Nothing

                    Using stream As System.IO.MemoryStream = New System.IO.MemoryStream()
                        imagelogo.Save(stream, System.Drawing.Imaging.ImageFormat.Png)
                        bitmapBytes = stream.ToArray()
                        stream.Close()
                    End Using

                    row1("Barcode") = bitmapBytes
                Catch ex As Exception
                End Try

                dtOne.Rows.Add(row1)
                childdescription = ""
                invoiceamount = ""
                childtrackingno = ""
                childcount = childcount + 1
            Next

        Catch ex As Exception
        End Try

        dsetGrid.Tables.Add(dtOne)
        Dim rds As ReportDataSource = New ReportDataSource("ShipmentDetails", dsetGrid.Tables(0))
        report.DataSources.Add(rds)
    End Sub
End Class