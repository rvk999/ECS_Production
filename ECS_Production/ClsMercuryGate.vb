'-------------------------------------------------------------------------------------------------- 
'File : ClsMercuryGate.cs
' 
'Description : Implements the Mercury Gate Carrier  
' 
'History: 
'Created  :  17-02-2012      : V.Indira Priyadarsini   
'Added    :  17-02-2012      : Functions       : GetMERCURYRates. 
'Updated  :  17-02-2012      : Converted source code from c# to VB for SAP
'Copyright (C) 2008 by ProcessWeaver Inc.. All Rights Reserved 
'------------------------------------------------------------------------------------------------------ 
Imports System.Data.OleDb
Imports System.Threading
Imports System.Net
Imports System.Xml
Imports System.Xml.Serialization
Imports System.Text
Imports System.Drawing.Printing
Imports System.Drawing
Imports System.Net.Mail
Imports System.IO
Public Class ClsMercuryGate
    Public Function GetMERCURYRates(ByVal strXML As String, ByVal tar As String)
        Try


            Dim strMGXML As String = ""
            Dim xml_doc As New XmlDocument
            xml_doc.LoadXml(strXML)
            Dim strTotalRequest As String = ""

            Dim strRequest As String = ""
            ' url ? userid= pass &request=strReqeust 
            Dim strUserNmae As String = xml_doc.GetElementsByTagName("USERNAME")(0).InnerText
            Dim strPassword As String = xml_doc.GetElementsByTagName("PASSWORD")(0).InnerText

            strRequest = "<RateRequest>"

            strRequest = strRequest & "<Constraints>"
            strRequest = strRequest & "<Contract></Contract>"
            strRequest = strRequest & "<Carrier></Carrier>"
            strRequest = strRequest & "<Mode></Mode>"
            strRequest = strRequest & "<ServiceFlags></ServiceFlags>"
            strRequest = strRequest & "</Constraints>"

            strRequest = strRequest & "<Items>"

            ' Dim NodeList As XmlNodeList = xml_doc.SelectNodes("/NOOFPACKAGES/PACKAGE")
            Dim i As Integer = Val(xml_doc.GetElementsByTagName("NOOFPACKAGES")(0).InnerText)
            For iRC As Integer = 0 To i - 1
                strRequest = strRequest & "<Item sequence='" & xml_doc.GetElementsByTagName("ITEMNUMBER")(iRC).InnerText.ToString() & "' " & "freightClass='" & xml_doc.GetElementsByTagName("FREIGHTCLASS")(iRC).InnerText & "'>"
                strRequest = strRequest & "<Weight units='" & xml_doc.GetElementsByTagName("WEIGHTUNITS")(0).InnerText & "'> " & xml_doc.GetElementsByTagName("wEIGHT")(iRC).InnerText & ""
                strRequest = strRequest & "</Weight>"
                strRequest = strRequest & "<Dimensions length='" & xml_doc.GetElementsByTagName("LENGTH")(0).InnerText & "' width='" & xml_doc.GetElementsByTagName("WIDTH")(0).InnerText & "' height='" & xml_doc.GetElementsByTagName("HEIGHT")(0).InnerText & "' units='in'/>"
                strRequest = strRequest & "</Item>"
            Next
            strRequest = strRequest & "</Items>"

            strRequest = strRequest & "<Events>"
            strRequest = strRequest & "<Event sequence='1' type='Pickup' date='" & xml_doc.GetElementsByTagName("SHIPDATE")(0).InnerText & "'>"
            strRequest = strRequest & "<Location>"
            strRequest = strRequest & "<City>" & xml_doc.GetElementsByTagName("SHIPFROMCITY")(0).InnerText & "</City>"
            strRequest = strRequest & "<State>" & xml_doc.GetElementsByTagName("SHIPFROMSTATE")(0).InnerText & "</State>"
            strRequest = strRequest & "<Zip>" & xml_doc.GetElementsByTagName("SHIPFROMZIPCODE")(0).InnerText & "</Zip>"
            strRequest = strRequest & "<Country>" & xml_doc.GetElementsByTagName("SHIPFROMCOUNTRY")(0).InnerText & "</Country>"
            strRequest = strRequest & "</Location>"
            strRequest = strRequest & "</Event>"
            strRequest = strRequest & "<Event sequence='2' type='Drop' date='" & xml_doc.GetElementsByTagName("SHIPDATE")(1).InnerText & "'>"
            strRequest = strRequest & "<Location>"
            strRequest = strRequest & "<City>" & xml_doc.GetElementsByTagName("SHIPTOCITY")(0).InnerText & "</City>"
            strRequest = strRequest & "<State>" & xml_doc.GetElementsByTagName("SHIPTOSTATE")(0).InnerText & "</State>"
            strRequest = strRequest & "<Zip>" & xml_doc.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText & "</Zip>"
            strRequest = strRequest & "<Country>" & xml_doc.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText & "</Country>"
            strRequest = strRequest & "</Location>"
            strRequest = strRequest & "</Event>"
            strRequest = strRequest & "</Events>"

            strRequest = strRequest & "</RateRequest>"

            Dim myRequestFDX As HttpWebRequest
            Dim strURL As String = "https://trendset.mercurygate.net/MercuryGate/inquiry/remoteXMLRating.jsp"
            Try
                strTotalRequest = strURL & "?" & "userid=" & strUserNmae & "&password=" & strPassword & "&request=" & strRequest
            Catch ex As Exception

            End Try
            ' send the total strrequest along with url

            myRequestFDX = CType(HttpWebRequest.Create(strTotalRequest), HttpWebRequest)

            myRequestFDX.AllowAutoRedirect = True
            myRequestFDX.Method = "POST"
            'myRequestFDX.ContentType = "application/x-www-form-urlencoded"
            myRequestFDX.ContentType = "text/html"

            'Create post stream       
            Dim RequestStreamFDX As Stream = myRequestFDX.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(strTotalRequest)
            RequestStreamFDX.Write(SomeBytes, 0, SomeBytes.Length)

            RequestStreamFDX.Close()
            'Send request and get response
            Try

                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim myResponseFDX As HttpWebResponse = CType(myRequestFDX.GetResponse(), HttpWebResponse)

                If myResponseFDX.StatusCode = HttpStatusCode.OK Then
                    Dim UR As String = myResponseFDX.ResponseUri.AbsoluteUri

                    'Get the stream.
                    Dim ReceiveStreamFDX As Stream = myResponseFDX.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    'send the stream to a reader. 
                    Dim readStream As StreamReader = New StreamReader(ReceiveStreamFDX, encode)
                    'Read the result
                    Dim Result As String = readStream.ReadToEnd()

                    'Return Result
                    Dim MyXml As XmlDocument = New XmlDocument
                    MyXml.LoadXml(Result)
                    Dim resmsg As String = "<MERCURY_RESPONSE>" & vbCrLf
                    Dim NodeList As XmlNodeList = MyXml.SelectNodes("RateResults/PriceSheets/PriceSheet")
                    ' Dim PriceSheets As Integer = Val(MyXml.GetElementsByTagName("PriceSheet")(0).InnerText)

                    For j As Integer = 0 To NodeList.Count - 1
                        resmsg = resmsg & "<RATES>" & vbCrLf
                        resmsg = resmsg & "<CARRIERNAME>" & MyXml.GetElementsByTagName("CarrierName")(j).InnerText & "</CARRIERNAME>" & vbCrLf
                        resmsg = resmsg & "<SERVICE>" & MyXml.GetElementsByTagName("Service")(j).InnerText & "</SERVICE>" & vbCrLf
                        resmsg = resmsg & "<SERVICEDAYS>" & MyXml.GetElementsByTagName("ServiceDays")(j).InnerText & "</SERVICEDAYS>" & vbCrLf
                        resmsg = resmsg & "<FREIGHT>" & MyXml.GetElementsByTagName("Total")(j).InnerText & "</FREIGHT>" & vbCrLf
                        resmsg = resmsg & "</RATES>" & vbCrLf
                    Next

                    resmsg = resmsg & "</MERCURY_RESPONSE>"

                    Dim fso, outputFile


                    fso = CreateObject("Scripting.FileSystemObject")
                    outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                    outputFile.Write(resmsg)
                    outputFile.close()
                End If

            Catch ex As Exception
                Dim resmsg As String = "<MERCURY_RESPONSE>" & vbCrLf
                resmsg = resmsg & "<Error>" & ex.Message.ToString() & "</Error>" & vbCrLf
                resmsg = resmsg & "</MERCURY_RESPONSE>"
                Dim fso, outputFile


                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
            End Try

        Catch ex As Exception
            Dim resmsg As String = "<MERCURY_RESPONSE>" & vbCrLf
            resmsg = resmsg & "<Error>" & ex.Message.ToString() & "</Error>" & vbCrLf
            resmsg = resmsg & "</MERCURY_RESPONSE>"

            Dim fso, outputFile


            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg)
            outputFile.close()
        End Try
        Return ""
    End Function

End Class
