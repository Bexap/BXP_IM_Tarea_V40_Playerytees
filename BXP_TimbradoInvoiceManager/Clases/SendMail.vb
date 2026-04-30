Imports System.Net.Security
Imports System.Security.Cryptography.X509Certificates
Imports System.Net

Public Class SendMail

    Public Property From As String
    Public Property Pass As String
    Public Property Server As String
    Public Property Port As Integer
    Public Property EnableSSl As Boolean


    'Contructor
    Public Sub New(ByVal sFrom As String, ByVal sPass As String,
                   ByVal sServer As String, ByVal iPort As Integer,
                   ByVal bSSL As Boolean)

        Me.From = sFrom
        Me.Pass = sPass
        Me.Server = sServer
        Me.Port = iPort
        Me.EnableSSl = bSSL

    End Sub

    Public Sub New()

        Me.From = "sapb1_mhmx@moethennessy.com"
        Me.Pass = "Hennessy52&"
        Me.Server = "10.6.46.4"
        Me.Port = 25

        Me.EnableSSl = False

    End Sub

    Public Function SendMail(ByVal sTo As String, ByVal sSubject As String,
                         ByVal sBody As String, Optional ByVal sFile As String = "",
                         Optional ByVal sFile2 As String = "",
                         Optional ByVal sFile3 As String = "") As Boolean


        Dim SmtpServer As New Net.Mail.SmtpClient()
        Dim mail As New Net.Mail.MailMessage()

        Funciones.Genericas.MostrarMensaje("Envio Correo Error 0 - " + sTo, Variables.Globales.FormasMensajes.BarraEstado)

        Funciones.Genericas.MostrarMensaje("Envio Correo Error 0 - sSubject " + sSubject, Variables.Globales.FormasMensajes.BarraEstado)
        Funciones.Genericas.MostrarMensaje("Envio Correo Error 0 - sBody " + sBody, Variables.Globales.FormasMensajes.BarraEstado)

        Funciones.Genericas.MostrarMensaje("Envio Correo Error 0 - sFile " + sFile, Variables.Globales.FormasMensajes.BarraEstado)
        Funciones.Genericas.MostrarMensaje("Envio Correo Error 0 - sFile2 " + sFile2, Variables.Globales.FormasMensajes.BarraEstado)

        Try

            System.Net.ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12

            ServicePointManager.ServerCertificateValidationCallback = Function(s As Object, certificate As X509Certificate, chain As X509Chain, sslPolicyErrors As SslPolicyErrors) True
            SmtpServer.Port = Me.Port
            SmtpServer.Host = Me.Server
            SmtpServer.EnableSsl = True
            SmtpServer.UseDefaultCredentials = False
            SmtpServer.DeliveryMethod = Net.Mail.SmtpDeliveryMethod.Network
            SmtpServer.Credentials = New Net.NetworkCredential(Me.From, Me.Pass)

        Catch ex As Exception
            Funciones.Genericas.MostrarMensaje("Envio Correo Error 1 - " + ex.Message, Variables.Globales.FormasMensajes.BarraEstado)
            Return False
        End Try

        Try
            mail = New Net.Mail.MailMessage()
            mail.From = New Net.Mail.MailAddress(Me.From)
            mail.To.Add(sTo)
            mail.Subject = sSubject
            mail.Body = sBody
            mail.IsBodyHtml = False
        Catch ex As Exception
            Funciones.Genericas.MostrarMensaje("Envio Correo Error 2 - " + ex.Message, Variables.Globales.FormasMensajes.BarraEstado)
            Return False
        End Try

        Try

            If Not String.IsNullOrEmpty(sFile) Then
                Dim ms As New IO.MemoryStream()
                mail.Attachments.Add(New Net.Mail.Attachment(sFile))

                If Not String.IsNullOrEmpty(sFile2) Then
                    mail.Attachments.Add(New Net.Mail.Attachment(sFile2))
                End If

                If Not String.IsNullOrEmpty(sFile3) Then
                    mail.Attachments.Add(New Net.Mail.Attachment(sFile3))
                End If

                Try
                    SmtpServer.Send(mail)
                Catch ex As Exception
                    Funciones.Genericas.MostrarMensaje("Envio Correo Error 3 - " + ex.Message, Variables.Globales.FormasMensajes.BarraEstado)
                    Return False
                End Try

                ms.Close()
                ms.Dispose()
                ms = Nothing
                mail.Attachments.Clear()
                GC.Collect()

                Return True
            Else
                SmtpServer.Send(mail)
                SmtpServer.Dispose()
                GC.Collect()

                Return True
            End If
        Catch ex As System.Net.Mail.SmtpException
            Funciones.Genericas.MostrarMensaje("Envio Correo Error 4 - " + ex.Message, Variables.Globales.FormasMensajes.BarraEstado)
            Return False
        End Try
        Return True
    End Function

End Class
