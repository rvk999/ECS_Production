Imports System.Windows.Forms
Public Class TransactionFilePath

    Private Sub TransactionFilePath_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        Try
            Try
                Dim objReader As New System.IO.StreamReader(Application.StartupPath & "\lookupfolder.txt", True)
                Me.TextBox1.Text = objReader.ReadLine
                Try
                    If Me.TextBox1.Text.StartsWith("%") Then
                        Me.CheckBox1.Checked = True
                    End If
                Catch ex As Exception

                End Try
                objReader.Close()
                objReader.Dispose()
            Catch ex As Exception
                Me.TextBox1.Text = lookupfolder & ""
            End Try

        Catch ex As Exception

        End Try
    End Sub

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
                    If System.IO.File.Exists(Application.StartupPath & "\lookupfolder.txt") Then
                        System.IO.File.Delete(Application.StartupPath & "\lookupfolder.txt")
                    End If
                Catch ex As Exception

                End Try


                Try
                    If Me.TextBox1.Text.StartsWith("%") Then
                        Using sw As New System.IO.StreamWriter(Application.StartupPath & "\lookupfolder.txt", True)
                            sw.WriteLine("%temp%")
                        End Using
                        Me.Close()
                        Exit Sub
                    End If
                   
                Catch ex As Exception

                End Try

                Try
                    Dim objWriter As New System.IO.StreamWriter(Application.StartupPath & "\lookupfolder.txt", True)
                    Try
                        Me.TextBox1.Text = Me.TextBox1.Text.Replace(vbCrLf, "")
                    Catch ex As Exception
                    End Try
                    If Me.TextBox1.Text.EndsWith("\") Then

                    Else
                        Me.TextBox1.Text = Me.TextBox1.Text & "\"
                    End If
                    objWriter.Write(Me.TextBox1.Text)
                    objWriter.Close()
                    labelpath = Me.TextBox1.Text
                    objWriter.Dispose()
                    lookupfolder = Me.TextBox1.Text


                    Try
                        If System.IO.File.Exists(lookupfolder & "Shipping\ecs\LabelPath.txt") Then
                        Else
                            labelpath = lookupfolder & "Shipping\"
                        End If

                    Catch ex As Exception

                    End Try



                    '' creating folders in lookup folder
                    Try


                        If lookupfolder.ToUpper <> lookupfolder & "" Then

                            Try
                                If Not System.IO.Directory.Exists(lookupfolder & "Shipping") Then
                                    System.IO.Directory.CreateDirectory(lookupfolder & "Shipping")
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If Not System.IO.File.Exists(lookupfolder & "Shipping\ECSLOG.txt") Then
                                    System.IO.File.Create(lookupfolder & "Shipping\ECSLOG.txt")
                                End If
                            Catch ex As Exception

                            End Try


                            Try
                                If Not System.IO.Directory.Exists(lookupfolder & "Shipping\ecs") Then
                                    System.IO.Directory.CreateDirectory(lookupfolder & "Shipping\ecs")
                                End If
                            Catch ex As Exception
                            End Try



                            Try
                                If Not System.IO.Directory.Exists(lookupfolder & "Shipping\XML") Then
                                    System.IO.Directory.CreateDirectory(lookupfolder & "Shipping\XML")
                                End If
                            Catch ex As Exception
                            End Try



                            Try
                                If Not System.IO.Directory.Exists(lookupfolder & "Shipping\ecs\request") Then
                                    System.IO.Directory.CreateDirectory(lookupfolder & "Shipping\ecs\request")
                                End If
                            Catch ex As Exception
                            End Try

                            Try
                                If Not System.IO.Directory.Exists(lookupfolder & "Shipping\ecs\Inttra") Then
                                    System.IO.Directory.CreateDirectory(lookupfolder & "Shipping\ecs\Inttra")
                                End If
                            Catch ex As Exception

                            End Try
                            If Not System.IO.Directory.Exists(lookupfolder & "Shipping\ecs\request\processed") Then
                                System.IO.Directory.CreateDirectory(lookupfolder & "Shipping\ecs\request\processed")
                            End If
                            If Not System.IO.Directory.Exists(lookupfolder & "Shipping\ecs\response") Then
                                System.IO.Directory.CreateDirectory(lookupfolder & "Shipping\ecs\response")
                            End If


                            Try
                                Dim s As String
                                For Each s In System.IO.Directory.GetFiles(lookupfolder & "Shipping\ecs\request")
                                    System.IO.File.Delete(s)
                                Next
                            Catch ex As Exception
                            End Try


                            '*******************************************************************************





                        End If


                    Catch ex As Exception
                    End Try

                    MsgBox("Transaction Path Successfully Saved.")
                    Me.Close()
                Catch ex As Exception

                End Try
            End If

        Catch ex As Exception

        End Try
    End Sub

    Private Sub CheckBox1_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles CheckBox1.CheckedChanged
        Try
            If Me.CheckBox1.Checked = True Then
                Me.TextBox1.Text = "%Temp%"
            Else
                Me.TextBox1.Text = "c:\"
            End If
        Catch ex As Exception

        End Try
    End Sub
End Class