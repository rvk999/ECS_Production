Imports System.IO
Imports System.Drawing
Imports System.Drawing.Imaging
Imports GenCode128
Imports System.Xml
Public Class PurolatorLabels_reprintProcess
    Public PRINTSTR As String = ""
    Public Function processReprint(ByVal sxml As String)
        Try

            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)

            For i As Integer = 0 To myxml.GetElementsByTagName("TrackingNumber").Count - 1

                PRINTSTR = labelpath & myxml.GetElementsByTagName("TrackingNumber")(i).InnerText & ".gif"
                Using PrintDocument2 As New Printing.PrintDocument
                    AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
                    PrintDocument2.DefaultPageSettings.Margins.Top = 0
                    PrintDocument2.DefaultPageSettings.Margins.Left = 0
                    PrintDocument2.DefaultPageSettings.Margins.Right = 0
                    PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                  
                    PrintDocument2.PrinterSettings.PrinterName = globalprinter
                    Try
                        PrintDocument2.Print()
                    Catch ex As Exception
                    End Try

                End Using

            Next


        Catch ex As Exception
        End Try
        Return ""
    End Function
    Private Sub PrintDocument2_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Image
        im = Image.FromFile(PRINTSTR)
        e.Graphics.DrawImage(im, 5, 5, 390, 600)
        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub
End Class
