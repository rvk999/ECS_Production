Imports System.Windows.Forms


Public Class WebPagePrinter
    Public urlpath As String
    Private frmPrint As Form
    Private frmPrintControl As WebBrowser

    Private ThreadTicketer As New Threading.AutoResetEvent(True)

    Private DryRun As Boolean = True

    Public Sub New(ByVal fname As String)

        Try
            Try
                System.IO.File.WriteAllText(lookupfolder & "Shipping\ECSLOG.txt", "")
            Catch ex As Exception
            End Try
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Printer Name is : " & fname)
                objWriter.Close()
            Catch ex As Exception
            End Try


            urlpath = fname
            frmPrint = New Form()
            frmPrintControl = New WebBrowser()
            frmPrintControl.Show()
            AddHandler frmPrintControl.DocumentCompleted, AddressOf printDocumentStage2
            frmPrint.Controls.Add(frmPrintControl)





            'WHY DO I DO THE SEEMINGLY DUMB THING BELOW?
            '
            'I'm glad you asked.
            '
            'If I do not first print something on the creation thread (which I'm hoping for the sake of this class is a form application's main thread, formless or not),
            'the event DocumentCompleted will for some reason NOT fire when called from background threads. I can't just invoke a delegate, either, unless I want to outright
            'Show() the form first. As such, I have to fake a print call here and then dynamically cancel later. After that, all calls from all threads work fine.
            frmPrintControl.Url = New Uri(urlpath) 'lookupfolder & "xmlxls\1.xml")


            System.Threading.Thread.Sleep(1000)
            Print(urlpath)
        Catch ex As Exception
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Exception fot connote : " & ex.Message)
                objWriter.Close()
            Catch ex1 As Exception
            End Try
        End Try
    End Sub

    Public Function Print(ByVal URL As String) As Boolean
        ThreadTicketer.WaitOne()

        Try
            frmPrintControl.Url = New Uri(URL)
        Catch ex As Exception
            MsgBox("Problem with URL: " & URL & vbCrLf & ex.Message)
            ThreadTicketer.Set()
            Return False
        End Try

        Return True
    End Function

    Private Sub printDocumentStage2(ByVal sender As System.Object, ByVal e As System.Windows.Forms.WebBrowserDocumentCompletedEventArgs)

        Try
            'If DryRun Then
            '    DryRun = False
            '    Console.WriteLine("Initialization ""dry run"" detected. Not printing.")
            '    ThreadTicketer.Set()
            '    Exit Sub
            'End If

            'Console.WriteLine("Printing document (stage 2): " & e.Url.ToString)
            DirectCast(sender, WebBrowser).Print()
            '' Console.WriteLine("Done printing (stage 2) of " & e.Url.ToString)
            ThreadTicketer.Set()
        Catch ex As Exception
            MsgBox("Print Document Stage 2 Exception : " & ex.Message)
        End Try
    End Sub


End Class
