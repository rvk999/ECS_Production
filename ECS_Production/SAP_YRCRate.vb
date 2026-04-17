Imports Microsoft.VisualBasic
Imports System.Net
Imports System.IO
Imports System.Xml
Imports System.Data.SqlClient
Imports System.Data
Imports System.Drawing
Imports System.Drawing.Imaging
Public Class SAP_YRCRate

    Public Function processRequest(ByVal sxml As String, ByVal tar As String) As String
        Dim OriginalResponseRequired As String = "0"
        Dim printerid As String = ""
        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""
        Dim urlstring As String = ""
        Dim packagexml() As String = Nothing
        Dim sourcexml As String = ""
        Dim internalversionid As String = ""
        Dim printcommercialinvoice As String = ""
        Dim RequestUserID As String = ""
        Dim RequestPassword As String = ""
        Dim SOAPActionURL As String = ""
        Dim ContentType As String = ""
        Dim processURLOnly As String = ""
        Dim MyXml As New XmlDocument
        MyXml.LoadXml(sxml)

        Dim configXML As New XmlDocument

        Try
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
            MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
            urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
            internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
            OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
            printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
            portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
            networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
            networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
            printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
            ' Taking additional data
            Try
                RequestUserID = configXML.GetElementsByTagName("RequestUserID")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                RequestPassword = configXML.GetElementsByTagName("RequestPassword")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                SOAPActionURL = configXML.GetElementsByTagName("SOAPActionURL")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                ContentType = configXML.GetElementsByTagName("ContentType")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                processURLOnly = configXML.GetElementsByTagName("ProcessURLOnly")(0).InnerText
            Catch ex As Exception

            End Try
            sxml = MyXml.OuterXml
            sxml = sxml.Replace("<PWC>", "")
            sxml = sxml.Replace("</PWC>", "")
        Catch ex As Exception

        End Try
        Try

            Dim myResponse As HttpWebResponse = Nothing
            ' strUrl = "https://my.yrc.com/dynamic/national/servlet?CONTROLLER="
            'Dim RateQuery As [String] = "com.rdwy.ec.rexcommon.proxy.http.controller.ProxyApiController&redir=/tfq561&LOGIN_USERID=tngpavilion&LOGIN_PASSWORD=pavilion1&BusId=66157259928&BusRole=Shipper&PaymentTerms=Prepaid&OrigCityName=SANTA CLARA&OrigStateCode=CA&OrigZipCode=95054&OrigNationCode=USA&DestCityName=FREMONT&DestStateCode=CA&DestZipCode=94536&DestNationCode=USA&ServiceClass=STD&PickupDate=20150127&TypeQuery=QUOTE&LineItemWeight1=600&LineItemNmfcClass1=50&LineItemCount=1&AccOption1=NTFY&AccOptionCount=1"
            Dim Result As [String], ResultXML As [String] = ""
            Try
                addquery(sxml)
                Dim myRequest As HttpWebRequest = DirectCast(HttpWebRequest.Create(urlstring), HttpWebRequest)
                myRequest.AllowAutoRedirect = False
                myRequest.Method = "GET"
                myRequest.ContentType = "application/x-www-form-urlencoded"
                myResponse = DirectCast(myRequest.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Then
                    'Dim ReceiveStream As Stream
                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim readStream As New StreamReader(ReceiveStream)
                    Result = readStream.ReadToEnd()
                    Try
                        System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                    Catch ex As Exception
                    End Try

                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(Result)
                    End Using



                End If


                Try
                    If myResponse.StatusCode = HttpStatusCode.Redirect Or myResponse.StatusCode = HttpStatusCode.MovedPermanently Then
                        Dim s As String = myResponse.Headers("Location")
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write("<Response><Error>URL Redirecting to(Use new URL ) : " & s & "</Error></Response>")
                        End Using

                    End If
                Catch ex As Exception
                End Try


            Catch e As WebException

                Dim objHTTPRes As HttpWebResponse = e.Response


                Dim objXML As New XmlDocument
                objXML.Load(objHTTPRes.GetResponseStream())



                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(objXML.OuterXml)
                End Using



            Catch ex As Exception
            End Try
            Catch ex As Exception
            End Try




        Return ""

    End Function
    Public Function addquery(ByVal query As String) As [String]
        Try
            Dim strpath As [String] = ""
            strpath = "{0}\LogFile\1.txt"
            strpath = [String].Format(strpath, System.Web.HttpContext.Current.Server.MapPath("~"))
            Dim FILE_NAME As String = (strpath)
            Dim objWriter As New System.IO.StreamWriter(FILE_NAME, True)
            objWriter.WriteLine(System.Environment.NewLine + "************************************************************************" + System.Environment.NewLine + query)
            objWriter.Close()
            ' MsgBox(ex.Message)
        Catch ex As Exception
        End Try
        Return ""
    End Function
End Class
