Public Class ManejoDirectorios
    Private Log As New Log

    Public Function Path() As String
        Return Replace(IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().GetName().CodeBase), "file:\", "")
    End Function

    Public Function CrearDirectorio(ByVal Dir As String) As Boolean
        Try
            System.IO.Directory.CreateDirectory(Dir)
            Return True
        Catch ex As Exception
            'Log.EscribirErrores(ex.Message)
            Return False
        End Try

    End Function

    Public Function BorrarDirectorio(ByVal Dir As String) As Boolean
        Try
            System.IO.Directory.Delete(Dir)
            Return True
        Catch ex As Exception
            'Log.EscribirErrores(ex.Message)
            Return False
        End Try
    End Function


    Public Function ValidarDirectorio(ByVal Dir As String) As Boolean
        If IO.Directory.Exists(Dir) Then
            Return True
        Else
            Return False
        End If
    End Function


End Class
