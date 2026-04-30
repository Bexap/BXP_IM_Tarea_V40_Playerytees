Public Class DatosDocumento
#Region "Atributos"
    Private sDocEntryCFDI As String
    Private sPAC As String
    Private sModoTimbrado As String
    Private sEstadoTimbrado As String
    Private sTipoDocOrigen As String
    Private sDocEntryDocOrigen As String
    Private sDocNumDocOrigen As String
#End Region

#Region "Propiedades"
    Public Property DocEntryCFDI As String
        Get
            DocEntryCFDI = sDocEntryCFDI
        End Get
        Set(value As String)
            sDocEntryCFDI = value
        End Set
    End Property

    Public Property PAC As String
        Get
            PAC = sPAC
        End Get
        Set(value As String)
            sPAC = value
        End Set
    End Property

    Public Property ModoTimbrado As String
        Get
            ModoTimbrado = sModoTimbrado
        End Get
        Set(value As String)
            sModoTimbrado = value
        End Set
    End Property

    Public Property EstadoTimbrado As String
        Get
            EstadoTimbrado = sEstadoTimbrado
        End Get
        Set(value As String)
            sEstadoTimbrado = value
        End Set
    End Property

    Public Property TipoDocOrigen As String
        Get
            TipoDocOrigen = sTipoDocOrigen
        End Get
        Set(value As String)
            sTipoDocOrigen = value
        End Set
    End Property

    Public Property DocEntryDocOrigen As String
        Get
            DocEntryDocOrigen = sDocEntryDocOrigen
        End Get
        Set(value As String)
            sDocEntryDocOrigen = value
        End Set
    End Property

    Public Property DocNumDocOrigen As String
        Get
            DocNumDocOrigen = sDocNumDocOrigen
        End Get
        Set(value As String)
            sDocNumDocOrigen = value
        End Set
    End Property
#End Region
End Class
