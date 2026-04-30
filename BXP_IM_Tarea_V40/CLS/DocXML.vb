Imports System.Xml

Public Class DocXML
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

    Public Function LeerConfig(ByVal Ar As String, ByVal Elemento As String) As String
        Dim xmlDoc As XmlDocument
        Dim arch As New ManejoArchivos
        Dim Directorio As String = "\CapaConfiguracion"
        Dim Archivo As String = "\CapaConfiguracion\" + Ar

        Try
            If CrearDirectorio(Directorio) Then
                If CrearArchivo(Archivo) Then
                    xmlDoc = New XmlDocument
                    xmlDoc.Load(arch.Path + Archivo)
                    Return xmlDoc.Item("Config").Item(Elemento).InnerText
                End If
            End If
        Catch ex As Exception
            Log.EscribirErrores(ex.Message)
            Return Nothing
        End Try
        Return Nothing
    End Function


End Class
