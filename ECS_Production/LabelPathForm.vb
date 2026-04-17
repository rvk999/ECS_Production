Public Class LabelPathForm


    Private Sub Button1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button1.Click
        Try
            Dim MyFolderBrowser As New System.Windows.Forms.FolderBrowserDialog

            ' Descriptive text displayed above the tree view control in the dialog box
            MyFolderBrowser.Description = "Select the Folder"

            ' Sets the root folder where the browsing starts from
            'MyFolderBrowser.RootFolder = Environment.SpecialFolder.MyDocuments

            ' Do not show the button for new folder
            MyFolderBrowser.ShowNewFolderButton = False

            Dim dlgResult As Windows.Forms.DialogResult = MyFolderBrowser.ShowDialog()

            If dlgResult = Windows.Forms.DialogResult.OK Then
                Me.TextBox1.Text = MyFolderBrowser.SelectedPath
                If Me.TextBox1.Text.EndsWith("\") Then
                Else
                    Me.TextBox1.Text = Me.TextBox1.Text & "\"
                End If
            End If
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Sub

    Private Sub Button2_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button2.Click
        Try
            Dim i As Integer = 1
            If i = 1 Then



                Try
                    If System.IO.File.Exists(lookupfolder & "Shipping\ecs\LabelPath.txt") Then
                        System.IO.File.Delete(lookupfolder & "Shipping\ecs\LabelPath.txt")
                    End If
                Catch ex As Exception

                End Try
                Try
                    If System.IO.File.Exists(lookupfolder & "Shipping\ecs\LabelMovePath.txt") Then
                        System.IO.File.Delete(lookupfolder & "Shipping\ecs\LabelMovePath.txt")
                    End If
                Catch ex As Exception

                End Try

                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\LabelPath.txt", True)
                    Try
                        Me.TextBox1.Text = Me.TextBox1.Text.Replace(vbCrLf, "")
                    Catch ex As Exception
                    End Try
                    objWriter.WriteLine(Me.TextBox1.Text)
                    Try
                        objWriter.WriteLine(Me.chkDoNotDelete.Checked)
                    Catch ex As Exception
                    End Try
                    Try
                        objWriter.WriteLine(Me.txtNoOfDays.Text.Trim())
                    Catch ex As Exception
                    End Try
                    objWriter.Close()
                    labelpath = Me.TextBox1.Text
                    objWriter.Dispose()

                    ' MsgBox("ECS Label Parth Successfully Saved.")
                    Me.Close()
                Catch ex As Exception

                End Try
                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\LabelMovePath.txt", True)
                    Try
                        Me.txtBoxMove.Text = Me.txtBoxMove.Text.Replace(vbCrLf, "")
                    Catch ex As Exception
                    End Try
                    objWriter.WriteLine(Me.txtBoxMove.Text)

                    Try
                        objWriter.WriteLine(Me.txtNoOfDaysMoved.Text.Trim())
                    Catch ex As Exception
                    End Try

                    objWriter.Close()
                    labelmovepath = Me.txtBoxMove.Text
                    objWriter.Dispose()

                    MsgBox("ECS Label Parth Successfully Saved.")
                    Me.Close()
                Catch ex As Exception

                End Try
            End If

        Catch ex As Exception

        End Try
    End Sub

    Private Sub LabelPath_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        Try
            Try
                Dim objReader As New System.IO.StreamReader(lookupfolder & "Shipping\ecs\LabelPath.txt", True)
                Me.TextBox1.Text = objReader.ReadLine
                Try
                    Me.chkDoNotDelete.Checked = objReader.ReadLine
                Catch ex As Exception
                End Try
                Try
                    Me.txtNoOfDays.Text = objReader.ReadLine
                Catch ex As Exception
                End Try
                objReader.Close()
                objReader.Dispose()
            Catch ex As Exception

            End Try
            Try
                Dim objReader As New System.IO.StreamReader(lookupfolder & "Shipping\ecs\LabelMovePath.txt", True)
                Me.txtBoxMove.Text = objReader.ReadLine

                Try
                    Me.txtNoOfDaysMoved.Text = objReader.ReadLine
                Catch ex As Exception
                End Try
                objReader.Close()
                objReader.Dispose()
            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try
    End Sub

    Private Sub Button3_Click(sender As Object, e As EventArgs) Handles Button3.Click
        Try
            Dim MyFolderBrowser As New System.Windows.Forms.FolderBrowserDialog

            ' Descriptive text displayed above the tree view control in the dialog box
            MyFolderBrowser.Description = "Select the Folder"

            ' Sets the root folder where the browsing starts from
            'MyFolderBrowser.RootFolder = Environment.SpecialFolder.MyDocuments

            ' Do not show the button for new folder
            MyFolderBrowser.ShowNewFolderButton = False

            Dim dlgResult As Windows.Forms.DialogResult = MyFolderBrowser.ShowDialog()

            If dlgResult = Windows.Forms.DialogResult.OK Then
                Me.txtBoxMove.Text = MyFolderBrowser.SelectedPath
                If Me.txtBoxMove.Text.EndsWith("\") Then
                Else
                    Me.txtBoxMove.Text = Me.txtBoxMove.Text & "\"
                End If
            End If
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Sub
End Class