Imports System.io
Imports System.Drawing

Imports System.Drawing.Printing
Public Class TXTFilePrintProcess
    Public PrintDocument_txt As New PrintDocument
    Dim fileToPrint As System.IO.StreamReader
    Dim printFont As System.Drawing.Font

    Public numberofcopies As Integer = 2


    Public Sub startPrinting(ByVal filename As String)


        AddHandler PrintDocument_txt.PrintPage, AddressOf PrintDocument_txt_PrintPage


        fileToPrint = New System.IO.StreamReader(filename)
        printFont = New System.Drawing.Font("Courier New", 10)
        PrintDocument_txt.DefaultPageSettings.Margins.Top = 1
        PrintDocument_txt.DefaultPageSettings.Margins.Left = 1
        PrintDocument_txt.DefaultPageSettings.Margins.Right = 1
        PrintDocument_txt.DefaultPageSettings.Margins.Bottom = 1
        PrintDocument_txt.DefaultPageSettings.Landscape = True
        PrintDocument_txt.DefaultPageSettings.PrinterSettings.Copies = numberofcopies
        PrintDocument_txt.Print()


        System.Threading.Thread.Sleep(3000)

        fileToPrint.Close()



    End Sub

    Private Sub PrintDocument_txt_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim yPos As Single = 0.0F
        Dim count As Integer = 0
        Dim leftMargin As Single = e.MarginBounds.Left
        Dim topMargin As Single = e.MarginBounds.Top
        Dim line As String = Nothing
        'Dim linesPerPage As Single = e.MarginBounds.Height / printFont.GetHeight(e.Graphics)
        Dim linesPerPage As Single = e.MarginBounds.Width / printFont.GetHeight(e.Graphics)
        While count < linesPerPage
            line = fileToPrint.ReadLine()
            If line Is Nothing Then
                Exit While
            End If
            yPos = topMargin + count * printFont.GetHeight(e.Graphics)
            e.Graphics.DrawString(line, printFont, Brushes.Black, leftMargin, yPos, New StringFormat())
            count += 1
        End While
        If line IsNot Nothing Then
            e.HasMorePages = True
        End If

    End Sub
End Class
