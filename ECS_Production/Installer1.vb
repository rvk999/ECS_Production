Imports System.ComponentModel
Imports System.Configuration.Install
Imports System.IO

Public Class Installer1

    Public Sub New()
        MyBase.New()

        'This call is required by the Component Designer.
        InitializeComponent()
        'Try
        '    Dim MatchingNames As System.Diagnostics.Process()
        '    Dim TargetName As String
        '    TargetName = System.Diagnostics.Process.GetCurrentProcess.ProcessName
        '    MatchingNames = System.Diagnostics.Process.GetProcessesByName(TargetName)
        '    If MatchingNames.Length > 1 Then
        '        MatchingNames(0).Kill()
        '    End If
        'Catch ex As Exception
        'End Try
        'Add initialization code after the call to InitializeComponent

    End Sub

    Public Overrides Sub Install(ByVal stateSaver As System.Collections.IDictionary)


        Try

            Try
                'MsgBox("installer started here")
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
                'MsgBox(lookupfolder & "Shipping created")
                If Not System.IO.Directory.Exists(lookupfolder & "Shipping\ecs") Then
                    System.IO.Directory.CreateDirectory(lookupfolder & "Shipping\ecs")
                End If



                'MsgBox(lookupfolder & "Shipping\ecs")
                If Not System.IO.Directory.Exists(lookupfolder & "Shipping\XML") Then
                    System.IO.Directory.CreateDirectory(lookupfolder & "Shipping\XML")
                End If
            Catch ex As Exception
            End Try

            Try
                'MsgBox(lookupfolder & "Shipping\XML")
                If Not System.IO.Directory.Exists(lookupfolder & "Shipping\LTL Labels") Then
                    System.IO.Directory.CreateDirectory(lookupfolder & "Shipping\XML")
                End If
                'MsgBox(lookupfolder & "Shipping\LTL Labels")
            Catch ex As Exception
            End Try

            Try
                If Not System.IO.Directory.Exists(lookupfolder & "Shipping\PA Labels") Then
                    System.IO.Directory.CreateDirectory(lookupfolder & "Shipping\XML")
                End If
            Catch ex As Exception

            End Try

            Try
                'MsgBox(lookupfolder & "Shipping\PA Labels")
                If Not System.IO.Directory.Exists(lookupfolder & "Shipping\Lables") Then
                    System.IO.Directory.CreateDirectory(lookupfolder & "Shipping\XML")
                End If
            Catch ex As Exception
            End Try
            'MsgBox(lookupfolder & "Shipping\PA Labels")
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
            Try
                If Not System.IO.Directory.Exists(lookupfolder & "Shipping\ecs\request\processed") Then
                    System.IO.Directory.CreateDirectory(lookupfolder & "Shipping\ecs\request\processed")
                End If
                If Not System.IO.Directory.Exists(lookupfolder & "Shipping\ecs\response") Then
                    System.IO.Directory.CreateDirectory(lookupfolder & "Shipping\ecs\response")
                End If

                'Create ATS Folder for ATS labels
                If Not System.IO.Directory.Exists(lookupfolder & "Shipping\ecs\ATS") Then
                    System.IO.Directory.CreateDirectory(lookupfolder & "Shipping\ecs\ATS")
                End If
            Catch ex As Exception
            End Try
            Try
                Dim s As String
                For Each s In System.IO.Directory.GetFiles(lookupfolder & "Shipping\ecs\request")
                    System.IO.File.Delete(s)
                Next
            Catch ex As Exception
            End Try
            MyBase.Install(stateSaver)
        Catch ex As Exception
        End Try
        'Try
        '    If System.IO.File.Exists(lookupfolder & "Documents and Settings\All Users\Start Menu\Programs\Startup\ECS_Thread.exe") Then
        '        System.IO.File.Delete(lookupfolder & "Documents and Settings\All Users\Start Menu\Programs\Startup\ECS_Thread.exe")
        '        System.IO.File.Copy(lookupfolder & "Program Files\ProcessWeaver Technologies\ECS_Thread\ECS_Thread.exe", lookupfolder & "Documents and Settings\All Users\Start Menu\Programs\Startup\ECS_Thread.exe")
        '    Else
        '        System.IO.File.Copy(lookupfolder & "Program Files\ProcessWeaver Technologies\ECS_Thread\ECS_Thread.exe", lookupfolder & "Documents and Settings\All Users\Start Menu\Programs\Startup\ECS_Thread.exe")
        '    End If
        'Catch ex As Exception
        'End Try
    End Sub

    'Public Overrides Sub UnInstall(ByVal stateSaver As System.Collections.IDictionary)

    '    Dim s As String

    '    For Each s In System.IO.Directory.GetFiles(lookupfolder & "Shipping\ecs\response")
    '        System.IO.File.Delete(s)
    '    Next s

    '    If System.IO.Directory.Exists(lookupfolder & "Shipping\ecs\response") Then
    '        System.IO.Directory.Delete(lookupfolder & "Shipping\ecs\response")
    '    End If

    '    For Each s In System.IO.Directory.GetFiles(lookupfolder & "Shipping\ecs\request\processed")
    '        System.IO.File.Delete(s)
    '    Next s

    '    If System.IO.Directory.Exists(lookupfolder & "Shipping\ecs\request\processed") Then
    '        System.IO.Directory.Delete(lookupfolder & "Shipping\ecs\request\processed")
    '    End If

    '    For Each s In System.IO.Directory.GetFiles(lookupfolder & "Shipping\ecs\request")
    '        System.IO.File.Delete(s)
    '    Next s

    '    If System.IO.Directory.Exists(lookupfolder & "Shipping\ecs\request") Then
    '        System.IO.Directory.Delete(lookupfolder & "Shipping\ecs\request")
    '    End If

    '    For Each s In System.IO.Directory.GetFiles(lookupfolder & "Shipping\ecs")
    '        System.IO.File.Delete(s)
    '    Next s

    '    If System.IO.Directory.Exists(lookupfolder & "Shipping\ecs") Then
    '        System.IO.Directory.Delete(lookupfolder & "Shipping\ecs")
    '    End If

    '    If System.IO.Directory.Exists(lookupfolder & "Shipping") Then
    '        System.IO.Directory.Delete(lookupfolder & "Shipping")
    '    End If

    '    MyBase.Uninstall(stateSaver)
    '    If System.IO.File.Exists(lookupfolder & "Documents and Settings\All Users\Start Menu\Programs\Startup\MyThread.exe") Then
    '        System.IO.File.Delete(lookupfolder & "Documents and Settings\All Users\Start Menu\Programs\Startup\MyThread.exe")
    '    End If
    'End Sub
End Class
