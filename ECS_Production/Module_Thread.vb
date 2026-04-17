Imports System.Drawing.Printing

Module Module_Thread
    Public labelpath As String = lookupfolder & "shipping\"
    Public LabelMovePath As String = lookupfolder & "shipping\Processed\"

    ' <summary>
    ' Get the IP Address of Printer
    ' </summary>
    ' <param name="sPrinterName"></param>
    ' <returns></returns>
    ' <remarks></remarks>
    Public Function GetIP_by_Printer(ByVal sPrinterName As String) As String

        For Each pr As String In PrinterSettings.InstalledPrinters 'Loop to get all printe names connected to this system
            If pr.Contains("\\") Then 'Checking if printer connected through network
                pr = pr.Remove(0, 1)
                Dim printe() As String = pr.Split("\") ' splitting the Printer String

                If printe(2).ToUpper = sPrinterName.ToUpper Then
                    'To get IP address
                    Dim h As System.Net.IPHostEntry = System.Net.Dns.GetHostEntry(printe(1))
                    '
                    Return h.AddressList.GetValue(0).ToString
                End If
            Else
                If pr.ToUpper = sPrinterName.ToUpper Then
                    'To get IP address
                    'Dim h As System.Net.IPHostEntry = System.Net.Dns.GetHostEntry(System.Environment.MachineName)
                    '
                    Return "127.0.0.1"
                End If
            End If
        Next

        Return Nothing
    End Function

    ' <summary>
    ' Get the System Name of Printer
    ' </summary>
    ' <param name="sPrinterName"></param>
    ' <returns></returns>
    ' <remarks></remarks>
    Public Function GetSystemname_by_Printer(ByVal sPrinterName As String) As String

        For Each pr As String In PrinterSettings.InstalledPrinters 'Loop to get all printe names connected to this system
            If pr.Contains("\\") Then 'Checking if printer connected through network
                pr = pr.Remove(0, 1)

                Dim printe() As String = pr.Split("\") ' splitting the Printer String

                If printe(2).ToUpper = sPrinterName.ToUpper Then
                    'Return system name
                    Return printe(1)
                End If
            Else
                If pr.ToUpper = sPrinterName.ToUpper Then
                    'To get IP address
                    Return Nothing
                End If
            End If
        Next

        Return Nothing
    End Function


End Module
