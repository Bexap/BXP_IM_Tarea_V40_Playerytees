Public Class DatosSociedad
#Region "Atributos"
    Private sTipoServidor As String
    Private sServidor As String
    Private sBaseDatos As String
    Private sUsuarioBD As String
    Private sPasswordBD As String
    Private sUsuarioSAP As String
    Private sPasswordSAP As String
#End Region

#Region "Propiedades"
    Public Property TipoServidor As String
        Get
            TipoServidor = sTipoServidor
        End Get
        Set(value As String)
            sTipoServidor = value
        End Set
    End Property

    Public Property Servidor As String
        Get
            Servidor = sServidor
        End Get
        Set(value As String)
            sServidor = value
        End Set
    End Property

    Public Property BaseDatos As String
        Get
            BaseDatos = sBaseDatos
        End Get
        Set(value As String)
            sBaseDatos = value
        End Set
    End Property

    Public Property UsuarioBD As String
        Get
            UsuarioBD = sUsuarioBD
        End Get
        Set(value As String)
            sUsuarioBD = value
        End Set
    End Property

    Public Property PasswordBD As String
        Get
            PasswordBD = sPasswordBD
        End Get
        Set(value As String)
            sPasswordBD = value
        End Set
    End Property

    Public Property UsuarioSAP As String
        Get
            UsuarioSAP = sUsuarioSAP
        End Get
        Set(value As String)
            sUsuarioSAP = value
        End Set
    End Property

    Public Property PasswordSAP As String
        Get
            PasswordSAP = sPasswordSAP
        End Get
        Set(value As String)
            sPasswordSAP = value
        End Set
    End Property
#End Region
End Class
