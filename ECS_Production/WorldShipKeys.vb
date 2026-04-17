Imports System.Xml
Public Class WorldShipKeys
    Public Function sendkeys(ByVal sXML As String, ByVal tar As String)
        Try

            Dim myxml As New XmlDocument
            myxml.LoadXml(sXML)
            Shell(myxml.GetElementsByTagName("Path")(0).InnerText)


            System.Windows.Forms.SendKeys.Send("%T")
            System.Windows.Forms.SendKeys.Send("t")
            System.Windows.Forms.SendKeys.Send("{DOWN}")
            System.Windows.Forms.SendKeys.Send("K")
            System.Windows.Forms.SendKeys.Send("1")
            System.Windows.Forms.SendKeys.Send("{BS}")
            System.Windows.Forms.SendKeys.Send("{BS}")
            System.Windows.Forms.SendKeys.Send("{BS}")
            System.Windows.Forms.SendKeys.Send("{BS}")
            System.Windows.Forms.SendKeys.Send("{BS}")
            System.Windows.Forms.SendKeys.Send("{BS}")
            System.Windows.Forms.SendKeys.Send("{BS}")
            System.Windows.Forms.SendKeys.Send("{BS}")
            ' System.Threading.Thread.Sleep(2000)
            Try
                System.Windows.Forms.SendKeys.Send(myxml.GetElementsByTagName("DeliveryNo")(0).InnerText.ToString)
            Catch ex As Exception
                MsgBox("@ Import Key :" & ex.Message)
            End Try
            System.Windows.Forms.SendKeys.Send("{ENTER}")
            System.Windows.Forms.SendKeys.Send("{F10}")


        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
        Return ""
    End Function
End Class
