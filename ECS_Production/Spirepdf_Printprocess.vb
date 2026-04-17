Imports System.Diagnostics
Imports System.IO
Imports Microsoft.VisualBasic
Imports Spire.Pdf
Public Class Spirepdf_Printprocess
    Public PrinterName As String = ""
    Public Filepath As String = ""
    Public NumberOfCopies As Integer = 1
    Public PrintStatus As Integer = 0
    Dim SprialPDFprint As String = ""
    'Dim objLog As New WriteLog()
    Public Function Print_Documents() As String
        Try
            writelog("Spire PDF printing Start : ")
            Try
                SprialPDFprint = System.Configuration.ConfigurationManager.AppSettings("SPRIALPDFPRINTTRUE")
            Catch ex1 As Exception
                writelog("SPRIALPDFPRINTTRUE LOG File Path: " & ex1.Message)
            End Try
            If SprialPDFprint.ToUpper = "TRUE" Then

                Try
                    Dim stream As Stream = File.OpenRead("license.elic.xml")
                    Spire.License.LicenseProvider.SetLicenseFileStream(stream)
                    'Spire.License.LicenseProvider.SetLicenseKey("license.elic.xml")
                    ''Spire.License.LicenseProvider.LoadLicense()
                    writelog("Spire PDF printing LOG File Path: " & Filepath & " :  Printer Name : " & PrinterName & " : Number of copies : " & NumberOfCopies.ToString())
                Catch ex As Exception
                    writelog("Spire PDF printing LOG File Path: " & ex.Message)
                End Try

                Dim pdfdocument As PdfDocument = New PdfDocument()
                pdfdocument.LoadFromFile(Filepath)
                pdfdocument.PrintSettings.PrinterName = PrinterName
                Try
                    If NumberOfCopies > 0 Then
                        pdfdocument.PrintSettings.Copies = NumberOfCopies
                    Else
                        pdfdocument.PrintSettings.Copies = 1
                    End If
                Catch ex As Exception
                    pdfdocument.PrintSettings.Copies = 1
                End Try
                'pdfdocument.PrintDocument.PrinterSettings.Copies = 1
                pdfdocument.Print()
                pdfdocument.Dispose()
                PrintStatus = 1
            Else
                Try
                    ' objLog.eventLog("Spire PDF printing error is : " & ex.Message.ToString(), "SpirePDFError")
                    RunExecutable(strPdfEXE, "/t """ & Filepath & """ """ & PrinterName & """")
                Catch ex1 As Exception
                    writelog("Spire PDF printing error Adobe is : " & ex1.Message.ToString())
                End Try
            End If
        Catch ex As Exception
            PrintStatus = 0
            Try
                writelog("Spire PDF printing error is : " & ex.Message.ToString())
                ' objLog.eventLog("Spire PDF printing error is : " & ex.Message.ToString(), "SpirePDFError")
                RunExecutable(strPdfEXE, "/t """ & Filepath & """ """ & PrinterName & """")
            Catch ex1 As Exception
                writelog("Spire PDF printing error Adobe is : " & ex1.Message.ToString())
            End Try

        End Try

        Return ""
    End Function

    Private Shared Sub RunExecutable(ByVal executable As String, ByVal arguments As String)
        Try
            Dim starter As New ProcessStartInfo(executable, arguments)
            starter.CreateNoWindow = True
            starter.RedirectStandardOutput = True
            starter.UseShellExecute = False
            Dim process As New Process()
            process.StartInfo = starter
            process.Start()

            System.Threading.Thread.Sleep(6000)
            Try
                process.Kill()
            Catch ex As Exception
            End Try

        Catch ex As Exception
            writelog("Adobe DC PDF printing error : " & ex.Message.ToString())
        End Try
    End Sub

    Public Function Print_Documents(ByVal intfrom As Integer, ByVal intTo As Integer) As String
        Try
            Dim pdfdocument As PdfDocument = New PdfDocument()
            pdfdocument.LoadFromFile(Filepath)
            pdfdocument.PrintSettings.PrinterName = PrinterName
            pdfdocument.PrintSettings.SelectPageRange(intfrom, intTo)
            Try
                If NumberOfCopies > 0 Then
                    pdfdocument.PrintSettings.Copies = NumberOfCopies
                Else
                    pdfdocument.PrintSettings.Copies = 1
                End If
            Catch ex As Exception
                pdfdocument.PrintSettings.Copies = 1
            End Try
            'pdfdocument.PrintDocument.PrinterSettings.Copies = 1
            pdfdocument.Print()
            pdfdocument.Dispose()
        Catch ex As Exception
            Try
                writelog("Spire PDF printing error is : " & ex.Message.ToString())
                ' objLog.eventLog("Spire PDF printing error is : " & ex.Message.ToString(), "SpirePDFError")
            Catch ex1 As Exception

            End Try

        End Try
        Return ""
    End Function
    Public Function Print_Documents(ByVal intData() As Integer) As String
        Try
            Dim pdfdocument As PdfDocument = New PdfDocument()
            pdfdocument.LoadFromFile(Filepath)
            pdfdocument.PrintSettings.PrinterName = PrinterName
            pdfdocument.PrintSettings.SelectSomePages(intData)
            Try
                If NumberOfCopies > 0 Then
                    pdfdocument.PrintSettings.Copies = NumberOfCopies
                Else
                    pdfdocument.PrintSettings.Copies = 1
                End If
            Catch ex As Exception
                pdfdocument.PrintSettings.Copies = 1
            End Try
            'pdfdocument.PrintDocument.PrinterSettings.Copies = 1
            pdfdocument.Print()
            pdfdocument.Dispose()
        Catch ex As Exception
            Try
                writelog("Spire PDF printing error is : " & ex.Message.ToString())
                ' objLog.eventLog("Spire PDF printing error is : " & ex.Message.ToString(), "SpirePDFError")
            Catch ex1 As Exception

            End Try

        End Try
        Return ""
    End Function
End Class
