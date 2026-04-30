Imports SAPbouiCOM

Namespace Variables
    ''' <summary>
    ''' Módulo que contiene variables globales
    ''' </summary>
    Module Globales
#Region "Variables"
        'Strings
        Private ReadOnly sNombreAddon As String = "BXP_InvoiceManagerUI"
        Private sRespuestaExploradorArchivos As String
        Private sVersionCFDI As String = "4.0"
        Private sRutaLog As String
        Private sTipoTimbrado As String

        'Booleanos
        Private bLicenciaActiva As Boolean
        Private bAddOnActivo As Boolean
        Private bTimbradoAutomaticoActivo As Boolean

        'Enums
        Public Enum ViasAcceso
            Word = 0
            Excel = 1
            Imagenes = 2
            Anexos = 3
            Ampliaciones = 4
            XML = 5
        End Enum

        Public SBOApp As Application
#End Region

#Region "Propiedades"
        ''' <summary>
        ''' Propiedad para manejar si la licencia esta activa o no
        ''' </summary>
        ''' <returns>True si el licenciamiento esta activo, false si no lo esta</returns>
        Public Property LicenciaActiva As Boolean
            Get
                LicenciaActiva = bLicenciaActiva
            End Get
            Set(value As Boolean)
                bLicenciaActiva = value
            End Set
        End Property

        ''' <summary>
        ''' Propiedad para obtener el nombre del Add-On
        ''' </summary>
        ''' <returns>Regresa el nombre del Add-On</returns>
        Public ReadOnly Property AddOn As String
            Get
                AddOn = sNombreAddon
            End Get
        End Property

        ''' <summary>
        ''' Propiedad para manejar su el Add-On esta activo o no desde la tabla de configuración
        ''' </summary>
        ''' <returns>True si esta activo, false si se desactivo desde la ventana de configuración</returns>
        Public Property AddOnActivo As Boolean
            Get
                AddOnActivo = bAddOnActivo
            End Get
            Set(value As Boolean)
                bAddOnActivo = value
            End Set
        End Property

        ''' <summary>
        ''' Propiedad para acceder al directorio devuelto al abrir el explorador de archivos
        ''' </summary>
        ''' <returns>Regresa el directorio seleccionado en el explorador de archivos</returns>
        Public Property RespuestaExploradorArchivos As String
            Get
                RespuestaExploradorArchivos = sRespuestaExploradorArchivos
            End Get
            Set(value As String)
                sRespuestaExploradorArchivos = value
            End Set
        End Property

        ''' <summary>
        ''' Propiedad para manejar si el timbrado automático esta activo o no
        ''' </summary>
        ''' <returns>Regresa true si esta habilitado, false si esta dehabilitado</returns>
        Public Property TimbradoAutomaticoActivo As Boolean
            Get
                TimbradoAutomaticoActivo = bTimbradoAutomaticoActivo
            End Get
            Set(value As Boolean)
                bTimbradoAutomaticoActivo = value
            End Set
        End Property

        Public Property VersionCFDI As String
            Get
                VersionCFDI = sVersionCFDI
            End Get
            Set(value As String)
                sVersionCFDI = value
            End Set
        End Property

        Public Property RutaLog As String
            Get
                RutaLog = sRutaLog
            End Get
            Set(value As String)
                sRutaLog = value
            End Set
        End Property

        Public Property TipoTimbrado As String
            Get
                TipoTimbrado = sTipoTimbrado
            End Get
            Set(value As String)
                sTipoTimbrado = value
            End Set
        End Property
#End Region
    End Module
End Namespace