Imports System
Imports System.Collections.Generic
Imports System.Text
Imports System.Threading
Imports System.Windows.Forms
Imports System.Net

'*********************************Simple Tray Icon sample DOTNET 2.0***********************************************
' * This class creates the notification icon that dotnet 2.0 offers.
' * It will be displaying the status of the application with appropiate icons.
' * It will have a contextmenu that enables the user to open the form or exit the application.
' * The form could be used to change settings of the app which in turn are saved in the app.config or some other file.
' * This formless, useless, notification sample does only chane the icon and balloontext.
' * NOTE:Chacker is a Singleton class so it will only allow to be instantiated once, and therefore only one instance.
' * I have done this to prevent more then one icon on the tray and to share data with the form (if any)
' *
' *****************************************************************************************************************

Class Checker
    'Implements IDisposable
    'Checker is a singleton
    Private Shared ReadOnly checker As New Checker()

    'timer
    Private IsDisposing As Boolean = False
    Private m_TimeOut As Integer = 10000
    '10 sec 
    Private timer As New System.Windows.Forms.Timer()

    'notify icon: prepare the icons we may use in the notification
    Private notify As NotifyIcon

    'GUI: the form is not loaded into memory before it used, after use it is removed from memory
    'The notification icon has a contextmenu
    'Private form As Form1
    Private formPresent As Boolean = False
    Private contextmenu As New ContextMenu()

    '*************************** Singleton *****************************************************************
    '         * Make the constructor private and create a public method that returns the object reference.
    '         * The method must be static to be able to be called from different classes at any given moment.
    '         * The object is created when the first reference is ask for.
    '         * After that no more instances are created.
    '*******************************************************************************************************

    Public Shared Function GetCheckerObject() As Checker
        Return checker
    End Function

    Private Sub New()
        'singleton so private constructor!
        'create menu
        'popup contextmenu when doubleclicked or when clicked in the menu.
        Dim item As New MenuItem("Restart", New EventHandler(AddressOf Menu_OnRestart))
        contextmenu.MenuItems.Add(item)
        'add a exit submenu item
        item = New MenuItem("Stop", New EventHandler(AddressOf Menu_OnExit))
        contextmenu.MenuItems.Add(item)

        'notifyicon
        notify = New NotifyIcon()
        notify.Icon = My.Resources.favicon
        notify.Text = "ECS_Production"
        notify.ContextMenu = contextmenu
        'AddHandler notify.DoubleClick, AddressOf notify_DoubleClick
        'show form when double clicked
        notify.Visible = True
    End Sub

    Private Sub Menu_OnRestart(ByVal sender As Object, ByVal e As EventArgs)
        Application.Restart()
    End Sub

    Protected Overrides Sub Finalize()
        Try
            Dispose()
        Finally
            MyBase.Finalize()
        End Try
    End Sub

    Public Sub Dispose()
        If Not IsDisposing Then
            timer.[Stop]()
            IsDisposing = True
        End If
    End Sub

    Private Sub Menu_OnExit(ByVal sender As Object, ByVal e As EventArgs)
        'be sure to call Application.Exit
        Dispose()
        notify.Visible = False
        End
        Application.Exit()
    End Sub
    Sub asi()
        Dim htprq As HttpWebRequest
        htprq = HttpWebRequest.Create("")

    End Sub
End Class

