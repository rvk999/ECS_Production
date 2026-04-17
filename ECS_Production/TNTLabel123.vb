Imports Converted_Image
Imports System.Drawing
Imports System.Xml
Imports System.Drawing.Printing

Public Class TNTLabel123

    Public printstr As String = ""
    Public strExportFile As String = ""
    Public carrier As String = ""
    Public PrintDocument2 As New PrintDocument


    Public Function PrintTNTLabel(ByVal strXMLPath As String, ByVal sPrinterID As String, ByVal trackingnumber As String)
        'Create an Object for Converted Image DLL
        Dim obj As New Converted_Image.ImageFromHtml

        obj.Height = 1600 ''"1600"
        obj.Width = 620 ''"615"
        Dim imag As System.Drawing.Image = obj.ConvertPage(strXMLPath)

        strExportFile = lookupfolder & "shipping\CONNOTE_" & trackingnumber & ".JPEG"
        imag.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Jpeg)
        Dim MyXmlDoc As New XmlDocument
        Try
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine(" '********************************** LABEL PRINTING *********************************************")
            objWriter.WriteLine("Printer is : " & sPrinterID & "                   Tracking Number is : " & trackingnumber)
            objWriter.Close()
        Catch ex As Exception

        End Try
        Try
            printstr = strExportFile
            If Not sPrinterID Is Nothing Then
                carrier = "TNT"
                Try
                    PrintDocument2.DefaultPageSettings.Margins.Top = 0
                    PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
                    PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
                    PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                    PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                    If sPrinterID = "" Then
                        PrintDocument2.PrinterSettings.PrinterName = DefaultPrinterName()
                    End If
                    Try
                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)

                        objWriter.WriteLine("Label is printing on  : " & PrintDocument2.PrinterSettings.PrinterName)
                        objWriter.Close()
                    Catch ex As Exception

                    End Try

                    PrintDocument2.Print()
                    'If File.Exists(printstr) Then
                    '    File.Delete(printstr)  
                    'End If
                Catch ex As Exception
                End Try
            End If
        Catch ex As Exception
        End Try



        Return ""
    End Function

    Public Shared Function DefaultPrinterName() As String
        Dim oPS As New System.Drawing.Printing.PrinterSettings

        Try
            DefaultPrinterName = oPS.PrinterName
        Catch ex As System.Exception
            DefaultPrinterName = ""
        Finally
            oPS = Nothing
        End Try
    End Function

End Class
