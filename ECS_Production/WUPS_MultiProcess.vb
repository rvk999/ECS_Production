Imports System.Xml

Public Class WUPS_MultiProcess

    Public Function processRequest(sxml As String, tar As String) As String

        Dim myxml As New XmlDocument
        Dim noofPackages As Integer = 0
        Try
            myxml.LoadXml(sxml)
            noofPackages = Convert.ToInt32(myxml.GetElementsByTagName("NumberofPackages")(0).InnerXml)
            Dim finalresponse As String = ""

            Dim bobj() As WUPS_PROCESS

            ReDim Preserve bobj(noofPackages)


            Dim t() As System.Threading.Thread
            ReDim Preserve t(noofPackages)

            For x As Integer = 0 To noofPackages - 1

                Dim rxml As String = sxml
                bobj(x) = New WUPS_PROCESS
                bobj(x).bSxml = rxml
                bobj(x).bTar = tar
                t(x) = New System.Threading.Thread(AddressOf bobj(x).processUPSShipment_New)
                t(x).Start()

            Next

            For x As Integer = 0 To noofPackages - 1
                t(x).Join()
                finalresponse = finalresponse & "<Response>" & vbCrLf
                'finalresponse = finalresponse & "<TransactionID>" & bobj(x).transactionid & "</TransactionID>" & vbCrLf
                finalresponse = finalresponse & bobj(x).bResponse
                finalresponse = finalresponse & "</Response>" & vbCrLf
            Next


            Using sw As New System.IO.StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write("<UPSResponse>" & finalresponse & "</UPSResponse>")
            End Using




            ''Return "<UPSResponse>" & finalresponse & "</UPSResponse>"
            'Dim fso, outputFile
            'fso = CreateObject("Scripting.FileSystemObject")
            'outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            'outputFile.Write("<UPSResponse>" & finalresponse & "</UPSResponse>")
            'outputFile.close()
            Return ""
        Catch ex As Exception
            'Return "<UPSResponse><Error>" & ex.Message & "</Error></UPSResponse>"
        End Try

        Return ""
    End Function
    Public Function processFedexRequest(sxml As String, tar As String) As String

        Dim myxml As New XmlDocument
        Dim noofPackages As Integer = 0
        Try
            myxml.LoadXml(sxml)
            noofPackages = Convert.ToInt32(myxml.GetElementsByTagName("NumberofPackages")(0).InnerXml)
            Dim finalresponse As String = ""

            Dim bobj() As Direct_FedExProcess

            ReDim Preserve bobj(noofPackages)


            Dim t() As System.Threading.Thread
            ReDim Preserve t(noofPackages)

            For x As Integer = 0 To noofPackages - 1

                Dim rxml As String = sxml
                bobj(x) = New Direct_FedExProcess
                bobj(x).bSxml = rxml
                bobj(x).bTar = tar
                t(x) = New System.Threading.Thread(AddressOf bobj(x).processMShipment)
                t(x).Start()

            Next

            For x As Integer = 0 To noofPackages - 1
                t(x).Join()
                finalresponse = finalresponse & "<Response>" & vbCrLf
                'finalresponse = finalresponse & "<TransactionID>" & bobj(x).transactionid & "</TransactionID>" & vbCrLf
                finalresponse = finalresponse & bobj(x).bResponse
                finalresponse = finalresponse & "</Response>" & vbCrLf
            Next





            'Return "<UPSResponse>" & finalresponse & "</UPSResponse>"
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write("<UPSResponse>" & finalresponse & "</UPSResponse>")
            outputFile.close()
            Return ""
        Catch ex As Exception
            'Return "<UPSResponse><Error>" & ex.Message & "</Error></UPSResponse>"
        End Try


    End Function
End Class
