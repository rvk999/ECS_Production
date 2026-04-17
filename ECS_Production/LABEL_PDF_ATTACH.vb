Imports System.IO
Imports System
Imports System.Text
Imports Microsoft.Reporting.WinForms
Imports System.Windows.Forms
Imports System.Drawing

Public Class LABEL_PDF_ATTACH
    Private m_streams As IList(Of Stream)
    Public trackno As String = ""

    Public Function createPDF(ByVal imgpath As String, ByVal trackingnumber As String)
        Try

            Try

                trackno = trackingnumber

                'me.DataSet1.DataTable1.Rows.Clear()
                Dim imagelogo As system.Drawing.Bitmap = System.Drawing.Image.FromFile(imgpath)
                imagelogo.RotateFlip(RotateFlipType.Rotate90FlipNone)
                Dim BitmapBytes As Byte()
                Using stream As New System.IO.MemoryStream
                    imagelogo.Save(stream, Imaging.ImageFormat.Bmp)
                    BitmapBytes = stream.ToArray
                End Using
                'Me.DataSet1.DataTable1.Rows.Add(system.Drawing.BitmapBytes)
                'Me.ReportViewer1.RefreshReport()


                Dim ds As New DataSet
                Dim dtPackItems As New DataTable
                Dim dcPackItems As DataColumn
                '                ds.Tables(0).Rows.Add(system.Drawing.BitmapBytes)

                dcPackItems = New DataColumn
                dcPackItems.DataType = System.Type.GetType("System.Byte[]")
                dcPackItems.AllowDBNull = False
                dcPackItems.Caption = "Image"
                dcPackItems.ColumnName = "Image"
                dtPackItems.Columns.Add(dcPackItems)

                'ds.Tables(0).Rows.Add(system.Drawing.BitmapBytes)

                Dim dpackRow As DataRow = dtPackItems.NewRow
                dpackRow("Image") = BitmapBytes

                dtPackItems.Rows.Add(dpackRow)
                ds.Tables.Add(dtPackItems)
                Dim rds As New ReportDataSource("DataSet1_DataTable1", ds.Tables(0))
                Dim ReportViewer1 As New ReportViewer
                ReportViewer1.LocalReport.ReportPath = Application.StartupPath & "\LabelPDF.rdlc"
                ReportViewer1.LocalReport.DataSources.Clear()
                ReportViewer1.LocalReport.DataSources.Add(rds)

                ReportViewer1.Refresh()
                Export(ReportViewer1.LocalReport)
            Catch ex As Exception

            End Try




        Catch ex As Exception

        End Try
        Return ""
    End Function


    Private Sub Export(ByVal report As LocalReport)
        Dim deviceInfo As String = ""

        deviceInfo = "<DeviceInfo>" + _
         "  <OutputFormat>PDF</OutputFormat>" + _
         "  <PageWidth>4.10in</PageWidth>" + _
         "  <PageHeight>6.10in</PageHeight>" + _
         "  <MarginTop>0.00in</MarginTop>" + _
         " <MarginLeft>0.00in</MarginLeft>" + _
         "  <MarginRight>0.00in</MarginRight>" + _
          "  <MarginBottom>0.00in</MarginBottom>" + _
         "</DeviceInfo>"
        Dim warnings() As Warning = Nothing
        m_streams = New List(Of Stream)()
        report.Render("PDF", deviceInfo, AddressOf CreateStream, warnings)
        Dim stream As Stream = Nothing
        For Each stream In m_streams
            stream.Position = 0
        Next
        Try
            stream.Dispose()
        Catch ex As Exception
        End Try
    End Sub

    Private Function CreateStream(ByVal name As String, ByVal fileNameExtension As String, ByVal encoding As Encoding, ByVal mimeType As String, ByVal willSeek As Boolean) As Stream
        Dim stream As Stream
        Dim strname As String = ""
        strname = lookupfolder & "shipping\UPS_PDF" & trackno '& ".PDF"
        stream = New FileStream(strname + "." + fileNameExtension, FileMode.Create)
        m_streams.Add(stream)
        Return stream
    End Function

End Class
