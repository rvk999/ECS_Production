Imports System.IO
Imports System.Net
Imports System.Xml

Public Class History


    Public Function clearHistory(ByVal strxml As String, ByVal tar As String)

        Try

            Dim MyXML As New XmlDocument
            MyXML.LoadXml(strxml)


            Dim PathCount As Integer = MyXML.GetElementsByTagName("Path").Count
            If PathCount > 0 Then
                For i As Integer = 0 To PathCount - 1
                    Dim strDirectory As String = ""
                    strDirectory = MyXML.GetElementsByTagName("Path")(0).InnerText


                    Dim di As New IO.DirectoryInfo(strDirectory)
                    Dim aryFi As IO.FileInfo() = di.GetFiles()
                    Dim fi As IO.FileInfo

                    For Each fi In aryFi
                        File.Delete(fi.FullName)
                    Next

                Next
            End If



            'Dim str() As String = System.IO.Directory.GetFileSystemEntries(lookupfolder & "shipping\ecs\request\processed\")
            'For i As Integer = 0 To str.Length - 1
            '    str(i) = str(i).ToUpper
            '    Dim file As New FileInfo(str(i))
            '    MsgBox(System.IO.File.GetLastWriteTime(str(i)))
            '    Dim fdt As DateTime = System.IO.File.GetLastWriteTime(str(i))
            '    If DateTime.Compare(Today, CDate(fdt)) > 0 Then
            '        MsgBox(fdt)
            '    End If

            'Next


        Catch ex As Exception

        End Try

        Return ""
    End Function

End Class