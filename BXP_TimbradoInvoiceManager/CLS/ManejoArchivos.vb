Public Class ManejoArchivos
    Private Log As New Log

    Public Function Path() As String
        Return Replace(IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().GetName().CodeBase), "file:\", "")
    End Function

    Public Function CrearArchivo(ByVal Arc As String) As Boolean
        Try
            System.IO.File.Create(Arc).Close()
            Return True
        Catch ex As Exception
            'Log.EscribirErrores(ex.Message)
            Return False
        End Try

    End Function

    Public Function BorrarArchivo(ByVal Arc As String) As Boolean
        Try
            System.IO.File.Delete(Arc)
            Return True
        Catch ex As Exception
            'Log.EscribirErrores(ex.Message)
            Return False
        End Try
    End Function

    Public Function ValidarArchivo(ByVal Arc As String) As Boolean
        If System.IO.File.Exists(Arc) Then
            Return True
        Else
            Return False
        End If
    End Function

End Class
