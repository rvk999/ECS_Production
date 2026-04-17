Imports ECS_Production.OLDDM
Imports System.IO
Imports System.Text
Imports System.Xml.Serialization
Public Class OLDDomain
    Public proxyurl As String = ""
    Public proxyport As Integer = 0

    Public Function getrates(ByVal sxml As String, ByVal tar As String)

        Dim opostalcode As String = Nothing
        Dim ocountry As String = Nothing
        Dim dpostalcode As String = Nothing
        Dim dcountry As String = Nothing
        Dim requestertype As String = "S"
        Dim user As String = Nothing
        Dim password As String = Nothing
        Dim account As String = Nothing
        Dim mexicocenter As String = Nothing
        Dim currency As String = "USD"
        Dim reference As String = Nothing


        Try

            Dim serviceobj As New ODRate_v1_0

            Dim itemobj() As Freight = Nothing
            Dim AcceObj() As Accessorial = Nothing

            Dim myxml As New Xml.XmlDocument
            myxml.LoadXml(sxml)
            Try
                proxyurl = myxml.GetElementsByTagName("ProxyAddress")(0).InnerText
                proxyport = Val(myxml.GetElementsByTagName("PortNo")(0).InnerText)
            Catch ex As Exception

            End Try


            Try

                opostalcode = myxml.GetElementsByTagName("OriginPostalCode")(0).InnerText
                ocountry = myxml.GetElementsByTagName("OriginCountry")(0).InnerText

                dpostalcode = myxml.GetElementsByTagName("DestinationPostalCode")(0).InnerText
                dcountry = myxml.GetElementsByTagName("DestinationCountry")(0).InnerText

                requestertype = myxml.GetElementsByTagName("RequestorType")(0).InnerText

                user = myxml.GetElementsByTagName("User")(0).InnerText
                password = myxml.GetElementsByTagName("Password")(0).InnerText
                account = myxml.GetElementsByTagName("Account")(0).InnerText

                'mexicocenter = myxml.GetElementsByTagName("Item").Count
                currency = myxml.GetElementsByTagName("Currency")(0).InnerText
                reference = myxml.GetElementsByTagName("Reference")(0).InnerText
            Catch ex As Exception

            End Try


            Dim i As Integer = 0
            Try
                i = myxml.GetElementsByTagName("Item").Count
                ReDim Preserve itemobj(i - 1)

            Catch ex As Exception
            End Try


            If i > 0 Then
                For ind As Integer = 0 To i - 1
                    Dim s As String = "<Item>" & myxml.GetElementsByTagName("Item")(ind).InnerXml & "</Item>"
                    Dim myxmldoc As New Xml.XmlDocument
                    myxmldoc.LoadXml(s)

                    itemobj(ind) = New Freight

                    itemobj(ind).nmfcClass = myxmldoc.GetElementsByTagName("Class")(0).InnerText
                    itemobj(ind).weight = myxmldoc.GetElementsByTagName("Weight")(0).InnerText
                    itemobj(ind).length = myxmldoc.GetElementsByTagName("Length")(0).InnerText
                    itemobj(ind).width = myxmldoc.GetElementsByTagName("Width")(0).InnerText
                    itemobj(ind).height = myxmldoc.GetElementsByTagName("Height")(0).InnerText
                    itemobj(ind).handlingUnits = myxmldoc.GetElementsByTagName("HandlingUnits")(0).InnerText
                    itemobj(ind).density = myxmldoc.GetElementsByTagName("Density")(0).InnerText
                Next
            End If


            Dim j As Integer = 0




            Try
                If myxml.GetElementsByTagName("ArrivalNotification")(0).InnerText.ToUpper = "TRUE" Then
                    ReDim Preserve AcceObj(j)
                    AcceObj(j) = New Accessorial
                    AcceObj(j).code = "ARN"
                    j = j + 1
                End If
            Catch ex As Exception
            End Try


            Try
                If myxml.GetElementsByTagName("CallForAppointment")(0).InnerText.ToUpper = "TRUE" Then
                    ReDim Preserve AcceObj(j)
                    AcceObj(j) = New Accessorial
                    AcceObj(j).code = "CA"
                    j = j + 1
                End If
            Catch ex As Exception
            End Try

            Try
                If myxml.GetElementsByTagName("HazardousMaterials")(0).InnerText.ToUpper = "TRUE" Then
                    ReDim Preserve AcceObj(j)
                    AcceObj(j) = New Accessorial
                    AcceObj(j).code = "HAZ"
                    j = j + 1
                End If
            Catch ex As Exception
            End Try



            Try
                If myxml.GetElementsByTagName("OverLengthLessThanTwentyFt")(0).InnerText.ToUpper = "TRUE" Then
                    ReDim Preserve AcceObj(j)
                    AcceObj(j) = New Accessorial
                    AcceObj(j).code = "OVL"
                    j = j + 1
                End If
            Catch ex As Exception
            End Try


            Try
                If myxml.GetElementsByTagName("OverLengthGreaterThanTwentyFt")(0).InnerText.ToUpper = "TRUE" Then
                    ReDim Preserve AcceObj(j)
                    AcceObj(j) = New Accessorial
                    AcceObj(j).code = "OV2"
                    j = j + 1
                End If
            Catch ex As Exception
            End Try


            Try
                If myxml.GetElementsByTagName("ResidentialPickupOrDelivery")(0).InnerText.ToUpper = "TRUE" Then
                    ReDim Preserve AcceObj(j)
                    AcceObj(j) = New Accessorial
                    AcceObj(j).code = "RDC"
                    j = j + 1
                End If
            Catch ex As Exception
            End Try


            Try
                If myxml.GetElementsByTagName("InsidePickupOrDelivery")(0).InnerText.ToUpper = "TRUE" Then
                    ReDim Preserve AcceObj(j)
                    AcceObj(j) = New Accessorial
                    AcceObj(j).code = "IDC"
                    j = j + 1
                End If
            Catch ex As Exception
            End Try


            Try
                If myxml.GetElementsByTagName("LiftGateService")(0).InnerText.ToUpper = "TRUE" Then
                    ReDim Preserve AcceObj(j)
                    AcceObj(j) = New Accessorial
                    AcceObj(j).code = "HYD"
                    j = j + 1
                End If
            Catch ex As Exception
            End Try


            Try
                If myxml.GetElementsByTagName("CodAmount").Count > 0 Then
                    ReDim Preserve AcceObj(j)
                    AcceObj(j) = New Accessorial
                    AcceObj(j).code = "COD"
                    AcceObj(j).value = myxml.GetElementsByTagName("CodAmount")(0).InnerText
                    j = j + 1
                End If
            Catch ex As Exception
            End Try


            Try
                If myxml.GetElementsByTagName("InsuranceAmount").Count > 0 Then
                    ReDim Preserve AcceObj(j)
                    AcceObj(j) = New Accessorial
                    AcceObj(j).code = "IND"
                    AcceObj(j).value = myxml.GetElementsByTagName("InsuranceAmount")(0).InnerText
                    j = j + 1
                End If
            Catch ex As Exception
            End Try



            Try

                If proxyurl <> "" And proxyport <> 0 Then
                    Dim myProxy As System.Net.WebProxy = New System.Net.WebProxy(proxyurl, proxyport)
                    serviceobj.Proxy = myProxy
                End If

            Catch ex As Exception

            End Try

            Dim result As RateResult = serviceobj.getRateEstimate(opostalcode, ocountry, dpostalcode, dcountry, requestertype, user, password, account, itemobj, AcceObj, "", currency, reference)

            Try
                WriteReply(result, lookupfolder & "shipping\xml\" & tar)
            Catch ex As Exception

            End Try

            Dim responsexml As String = ""

            Try
                If result.errorMessages.Length > 0 Then
                    responsexml = "<Response>" & vbCrLf
                    For er As Integer = 0 To result.errorMessages.Length - 1
                        responsexml = responsexml & "<Error>" & result.errorMessages(er) & "</Error>" & vbCrLf
                    Next

                    responsexml = responsexml & "</Response>"

                    Try
                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                        objWriter.WriteLine(responsexml)
                        objWriter.Close()
                    Catch ex As Exception
                    End Try
                    Return ""
                     Return ""
                End If
            Catch ex As Exception
            End Try


            Try

                responsexml = "<Response>" & vbCrLf
                responsexml = responsexml & "<NetFreight>" & result.rateEstimate.netFreightCharge & "</NetFreight>" & vbCrLf

                Try
                    responsexml = responsexml & "<TransitTime>" & result.destinationCitiesArray(0).serviceDays & "</TransitTime>" & vbCrLf
                Catch ex As Exception

                End Try
                responsexml = responsexml & "</Response>"

                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                    objWriter.WriteLine(responsexml)
                    objWriter.Close()
                Catch ex As Exception
                End Try

            Catch ex As Exception

            End Try
            

        Catch ex As Exception
        End Try
            Return ""
    End Function
    Public Sub WriteReply(ByVal request As RateResult, ByVal filename As String)
        Try
            If File.Exists(filename) Then File.Delete(filename)
            Dim serializer As New XmlSerializer(GetType(RateResult))
            Dim writer As TextWriter = New StreamWriter(filename)
            serializer.Serialize(writer, request)
            writer.Close()
        Catch ex As Exception
        End Try
    End Sub

    Public Sub WriteRequest(ByVal request As ODRate_v1_0, ByVal filename As String)
        Try
            If File.Exists(filename) Then File.Delete(filename)
            Dim serializer As New XmlSerializer(GetType(RateResult))
            Dim writer As TextWriter = New StreamWriter(filename)
            serializer.Serialize(writer, request)
            writer.Close()
        Catch ex As Exception
        End Try
    End Sub

End Class
