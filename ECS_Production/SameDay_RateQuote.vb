Imports ECS_Production.ca.dayross
Imports System.Xml
Public Class SameDay_RateQuote

    Public Function getRates(ByVal sxml As String, ByVal tar As String)
        Dim resp As String = ""
        Try
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)

            Dim objShipmentServices As New ShipmentServices
            Dim objShipment As New Shipment

            Dim objShipmentAddress As New ShipmentAddress
            objShipmentAddress.Address1 = myxml.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText '"9100, rue du Parcours" '
            ' objShipmentAddress.Address2 = myxml.GetElementsByTagName("SHIPFROMADDRESS2")(0).InnerText
            objShipmentAddress.Country = myxml.GetElementsByTagName("SHIPFROMCOUNTRY")(0).InnerText '"CA" '
            objShipmentAddress.PostalCode = myxml.GetElementsByTagName("SHIPFROMZIPCODE")(0).InnerText '"H1J2Z1" '
            objShipmentAddress.Province = myxml.GetElementsByTagName("SHIPFROMSTATE")(0).InnerText '"QC" '
            objShipmentAddress.City = myxml.GetElementsByTagName("SHIPFROMCITY")(0).InnerText '"Anjou" '


            Dim objConsigneeAddress As New ShipmentAddress
            'objConsigneeAddress.Address1 = myxml.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText
            'objConsigneeAddress.Address2 = myxml.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText
            objConsigneeAddress.Country = myxml.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText '"CA" '
            objConsigneeAddress.PostalCode = myxml.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText ' "L5S1Y2" '
            objConsigneeAddress.Province = myxml.GetElementsByTagName("SHIPTOSTATE")(0).InnerText '"ON" '
            objConsigneeAddress.City = myxml.GetElementsByTagName("SHIPTOCITY")(0).InnerText '"Mississauga" '

            Dim objItems As New List(Of ShipmentItem)()

            For i As Integer = 0 To myxml.GetElementsByTagName("ITEM").Count - 1
                Dim objShipmentItem As New ShipmentItem()
                Try
                    objShipmentItem.Height = myxml.GetElementsByTagName("HEIGHT")(i).InnerText
                    objShipmentItem.Length = myxml.GetElementsByTagName("LENGTH")(i).InnerText
                    objShipmentItem.Width = myxml.GetElementsByTagName("WIDTH")(i).InnerText
                    If myxml.GetElementsByTagName("DIMENSIONUNITS")(i).InnerText.ToUpper = "IN" Then
                        objShipmentItem.LengthUnit = LengthUnit.Inches
                    Else
                        objShipmentItem.LengthUnit = LengthUnit.Centimeters
                    End If
                Catch ex As Exception
                End Try

                objShipmentItem.Pieces = myxml.GetElementsByTagName("PIECES")(i).InnerText
                objShipmentItem.Weight = myxml.GetElementsByTagName("WEIGHT")(i).InnerText
                objShipmentItem.WeightUnit = WeightUnit.Pounds
                Try
                    If myxml.GetElementsByTagName("WEIGHTUNITS")(i).InnerText.ToUpper = "LB" Then
                        objShipmentItem.WeightUnit = WeightUnit.Pounds
                    Else
                        objShipmentItem.WeightUnit = WeightUnit.Kilograms
                    End If
                Catch ex As Exception

                End Try
                objShipmentItem.Description = myxml.GetElementsByTagName("DESCRIPTION")(0).InnerText
                objItems.Add(objShipmentItem)

            Next

            objShipment.ShipperAddress = objShipmentAddress
            objShipment.ConsigneeAddress = objConsigneeAddress
            objShipment.Items = objItems.ToArray()
            objShipment.ShipmentType = ca.dayross.ShipmentType.Quote
            objShipment.PaymentType = PaymentType.Unknown
            objShipment.MeasurementSystem = MeasurementSystem.Unknown
            objShipment.Division = Division.Sameday

            objShipment.BillToAccount = myxml.GetElementsByTagName("BILLINGACCOUNT")(0).InnerText

            ' objShipmentServices.Url = "http://dayross.ca/public/shipmentservices.asmx"


            Dim s() As ServiceLevels = objShipmentServices.GetRate2(Division.Sameday, myxml.GetElementsByTagName("USERID")(0).InnerText, myxml.GetElementsByTagName("PASSWORD")(0).InnerText, objShipment)



            Try
                If s.Length > 0 Then
                    For x As Integer = 0 To s.Length - 1
                        resp = resp & "<SERVICE>" & vbCrLf
                        resp = resp & "<NAME>" & s(x).Description & "</NAME>" & vbCrLf
                        resp = resp & "<CODE>" & s(x).ServiceLevelCode & "</CODE>" & vbCrLf
                        resp = resp & "<ESTIMATEDDELIVERYDATE>" & s(x).ExpectedDeliveryDate.Value & "</ESTIMATEDDELIVERYDATE>" & vbCrLf
                        resp = resp & "<TOTALFREIGHT>" & s(x).TotalAmount & "</TOTALFREIGHT>" & vbCrLf
                        resp = resp & "</SERVICE>" & vbCrLf
                    Next
                End If
            Catch ex As Exception
            End Try

            resp = "<RESPONSE>" & vbCrLf & resp & vbCrLf & "</RESPONSE>"



           

        Catch ex As Exception
            resp = "<RESPONSE>" & vbCrLf & "<ERROR>" & ex.Message & "</ERROR>" & vbCrLf & "</RESPONSE>"

        End Try


        Try
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
            objWriter.WriteLine(resp)
            objWriter.Close()
            objWriter.Dispose()
        Catch ex As Exception
        End Try
        Return ""
    End Function

End Class
