Public Class DocTxt
    Private Log As New Log
    Public Function CrearDirectorio(ByVal dir As String) As Boolean
        Dim Directorio As New ManejoDirectorios
        Try
            If Directorio.ValidarDirectorio(Directorio.Path + dir) = True Then
                Return True
            Else
                If Directorio.CrearDirectorio(Directorio.Path + dir) = True Then
                    Return True
                Else
                    Return False
                End If
            End If
        Catch ex As Exception
            Log.EscribirErrores(ex.Message)
            Return False
        End Try
    End Function

    Public Function CrearArchivo(ByVal Arc As String) As Boolean
        Dim Archivo As New ManejoArchivos
        Try
            If Archivo.ValidarArchivo(Archivo.Path + Arc) = True Then
                Return True
            Else
                If Archivo.CrearArchivo(Archivo.Path + Arc) = True Then
                    Return True
                Else
                    Return False
                End If
            End If
        Catch ex As Exception
            Log.EscribirErrores(ex.Message)
            Return False
        End Try
    End Function

    Public Function Escribir(ByVal Texto As String, ByVal NombreArchivo As String, Optional ByVal Directorio As String = "") As Boolean
        Dim File As System.IO.StreamWriter
        Dim arch As New ManejoArchivos
        Dim Archivo As String

        Try

            If Directorio = "" Then
                Archivo = NombreArchivo
                If Not CrearArchivo(Archivo) Then
                    Return False
                End If
            Else
                Archivo = Directorio + NombreArchivo
                If Not CrearDirectorio(Directorio) Then
                    Return False
                End If
                If Not CrearArchivo(Archivo) Then
                    Return False
                End If
            End If

            File = New System.IO.StreamWriter(arch.Path + Archivo, True)
            File.WriteLine(Texto)
            File.Flush()
            File.Close()
            Return True
        Catch ex As Exception
            Return False
        End Try
        Return False
    End Function
End Class
