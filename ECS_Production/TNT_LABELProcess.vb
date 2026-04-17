Imports System.Xml
Imports System.IO
Imports System.Text
Imports System.Net
Public Class TNT_LABELProcess
    Public Function processLabelRequest(ByVal sxml As String, ByVal tar As String)

        Dim weightxml As String = ""
        Dim configxml As String = ""
        Dim Account As String = ""
        Dim proxyaddress As String = ""
        Dim portno As String
        Dim reference1 As String = ""
        Dim reference2 As String = ""

        Dim pno As Integer = 0
        Dim sPrinterid As String = ""
        Dim dgoption As String = ""
        Dim euclearnce As String = ""

        Dim MyXMLDocument As New XmlDocument
        MyXMLDocument.LoadXml(sxml)




        Try
            Account = MyXMLDocument.GetElementsByTagName("ACCOUNT")(0).InnerText
        Catch ex As Exception
        End Try
        Try
            proxyaddress = ""
            portno = ""
            proxyaddress = MyXMLDocument.GetElementsByTagName("ProxyUrl")(0).InnerText
            portno = MyXMLDocument.GetElementsByTagName("PortNo")(0).InnerText
            pno = Val(portno)
        Catch ex As Exception
        End Try

        Try
            dgoption = MyXMLDocument.GetElementsByTagName("DG")(0).InnerText
        Catch ex As Exception
        End Try
        Try
            reference1 = MyXMLDocument.GetElementsByTagName("Reference1")(0).InnerText
            reference2 = MyXMLDocument.GetElementsByTagName("Reference2")(0).InnerText
        Catch ex As Exception
        End Try


        Dim testobj As New TNTLabelGenerator
        Try
            testobj.configxml = configxml
        Catch ex As Exception
        End Try
        Try
            testobj.reference1 = reference1
            testobj.reference2 = reference2
        Catch ex As Exception
        End Try



        Try
            Dim e As XmlElement
            e = MyXMLDocument.SelectSingleNode("/ESHIPPER/Reference1")
            e.ParentNode.RemoveChild(e)
        Catch ex As Exception
        End Try
        Try
            Dim e As XmlElement
            e = MyXMLDocument.SelectSingleNode("/ESHIPPER/Reference2")
            e.ParentNode.RemoveChild(e)
        Catch ex As Exception
        End Try
        Try
            euclearnce = MyXMLDocument.GetElementsByTagName("EUClearance")(0).InnerText
            If dgoption = "" Then
                dgoption = euclearnce
            Else
                dgoption = dgoption & ", " & euclearnce
            End If
        Catch ex As Exception
        End Try

        Try
            configxml = MyXMLDocument.GetElementsByTagName("HUDocTab")(0).OuterXml
            Dim e As XmlElement
            e = MyXMLDocument.SelectSingleNode("/ESHIPPER/HUDocTab")
            e.ParentNode.RemoveChild(e)
        Catch ex As Exception
        End Try


        Try

            weightxml = "<A>" & MyXMLDocument.GetElementsByTagName("WeightDetails")(0).InnerXml & "</A>"
            Dim e As XmlElement
            e = MyXMLDocument.SelectSingleNode("/ESHIPPER/WeightDetails")
            e.ParentNode.RemoveChild(e)
        Catch ex As Exception

        End Try
        Try
            Dim e As XmlElement
            e = MyXMLDocument.SelectSingleNode("/ESHIPPER/ProxyUrl")
            e.ParentNode.RemoveChild(e)
        Catch ex As Exception
        End Try


        Try
            Dim e As XmlElement
            e = MyXMLDocument.SelectSingleNode("/ESHIPPER/PrinterID")
            e.ParentNode.RemoveChild(e)
        Catch ex As Exception
        End Try

        Try
            Dim p As XmlElement
            p = MyXMLDocument.SelectSingleNode("/ESHIPPER/PortNo")
            p.ParentNode.RemoveChild(p)
        Catch ex As Exception
        End Try

        Try
            Dim d As XmlElement
            d = MyXMLDocument.SelectSingleNode("/ESHIPPER/DG")
            d.ParentNode.RemoveChild(d)
        Catch ex As Exception
        End Try


        Try
            Dim d1 As XmlElement
            d1 = MyXMLDocument.SelectSingleNode("/ESHIPPER/EUClearance")
            d1.ParentNode.RemoveChild(d1)
        Catch ex As Exception
        End Try

        Try
            Dim f As XmlElement
            f = MyXMLDocument.SelectSingleNode("/ESHIPPER/lineOfBusiness")
            f.ParentNode.RemoveChild(f)
        Catch ex As Exception

        End Try

        Try
            Dim g As XmlElement
            g = MyXMLDocument.SelectSingleNode("/ESHIPPER/groupId")
            g.ParentNode.RemoveChild(g)
        Catch ex As Exception

        End Try


        Try
            Dim h As XmlElement
            h = MyXMLDocument.SelectSingleNode("/ESHIPPER/subGroupId")
            h.ParentNode.RemoveChild(h)
        Catch ex As Exception

        End Try

        Try
            Dim k As XmlElement
            k = MyXMLDocument.SelectSingleNode("/ESHIPPER/id")
            k.ParentNode.RemoveChild(k)
        Catch ex As Exception

        End Try
        Try
            sxml = MyXMLDocument.InnerXml
        Catch ex As Exception
        End Try


        Dim test_labelresult As String = testobj.processLabelRequest(sxml, MyXMLDocument.GetElementsByTagName("CONNUMBER")(0).InnerText, proxyaddress, pno, sPrinterid, dgoption, weightxml)

        If test_labelresult = "" Then

            Dim er As String = ""
            er = er & "<TNTReply>" & vbCrLf
            er = er & "<Status>"
            er = er & "Label Processed sucessfully ."
            er = er & "</Status>" & vbCrLf
            er = er & "</TNTReply>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.WriteLine(er)
            End Using
        Else

            Dim er As String = ""
            er = er & "<TNTReply>" & vbCrLf
            er = er & "<Error>"
            er = er & test_labelresult
            er = er & "</Error>" & vbCrLf
            er = er & "</TNTReply>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.WriteLine(er)
            End Using

        End If


        Return ""
    End Function

End Class
