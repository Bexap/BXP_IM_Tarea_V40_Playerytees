Public Class Log

    Public Function EscribirErrores(ByVal Err As String) As Boolean
        Dim EscribirTxt As New DocTxt
        Dim Arch As New ManejoArchivos

        Dim StrError As String = ""
        Try
            StrError = DateTime.Now.ToString("dd/MM/yyyy") + " - " + DateTime.Now.ToString("HH:mm:ss tt") + " - " + Err
            EscribirTxt.Escribir(StrError, "\Errores_" + DateTime.Now.ToString("yyyy_MM_dd") + ".txt")
            Return True
        Catch ex As Exception
            Return False
        End Try
        Return False
    End Function

    Public Function EscribirCorreo(ByVal Err As String) As Boolean
        Dim EscribirTxt As New DocTxt
        Dim Arch As New ManejoArchivos

        Dim StrError As String = ""
        Try
            StrError = DateTime.Now.ToString("dd/MM/yyyy") + " - " + DateTime.Now.ToString("HH:mm:ss tt") + " - " + Err
            EscribirTxt.Escribir(StrError, "\Correo_" + DateTime.Now.ToString("yyyy_MM_dd") + ".txt")
            Return True
        Catch ex As Exception
            Return False
        End Try
        Return False
    End Function

    Public Function Traza(ByVal Err As String) As Boolean
        Dim EscribirTxt As New DocTxt
        Dim Arch As New ManejoArchivos

        Dim StrError As String = ""
        Try
            StrError = DateTime.Now.ToString("dd/MM/yyyy") + " - " + DateTime.Now.ToString("HH:mm:ss tt") + " - " + Err
            EscribirTxt.Escribir(StrError, "\Traza_" + DateTime.Now.ToString("yyyy_MM_dd") + ".txt")
            Return True
        Catch ex As Exception
            Return False
        End Try
        Return False
    End Function

End Class
