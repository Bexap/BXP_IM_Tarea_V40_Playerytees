Imports SAPbouiCOM
Imports System.Text

Namespace Variables
    ''' <summary>
    ''' Módulo que contiene variables globales
    ''' </summary>
    Module Globales
#Region "Variables"
        'Strings
        Private ReadOnly sNombreAddon As String = "BXP_InvoiceManagerUI"
        Private sVersionCFDI As String = "4.0"
        Private sRutaLog As String
        Private sCadenaMensajes As StringBuilder

        'Objetos
        Private eOrigen As Origenes

        'Objetos SAP
        Private sboDI As SAPbobsCOM.Company
        Private sboUI As Application

        'Enums
        Public Enum ViasAcceso
            Word = 0
            Excel = 1
            Imagenes = 2
            Anexos = 3
            Ampliaciones = 4
            XML = 5
        End Enum

        Public Enum FormasMensajes
            CajaTexto = 0
            BarraEstado = 1
            Caja_y_Barra = 2
        End Enum

        Public Enum Origenes
            AddOn = 0
            Servicio = 1
            MonitorDocumentos = 2
        End Enum
#End Region

#Region "Propiedades"
        Public ReadOnly Property AddOn As String
            Get
                AddOn = sNombreAddon
            End Get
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

        Public Property DI_API As SAPbobsCOM.Company
            Get
                DI_API = sboDI
            End Get
            Set(value As SAPbobsCOM.Company)
                sboDI = value
            End Set
        End Property

        Public Property UI_API As Application
            Get
                UI_API = sboUI
            End Get
            Set(value As SAPbouiCOM.Application)
                sboUI = value
            End Set
        End Property

        Public Property Sistema_Origen As Origenes
            Get
                Sistema_Origen = eOrigen
            End Get
            Set(value As Origenes)
                eOrigen = value
            End Set
        End Property

        Public Property CadenaMensaje As StringBuilder
            Get
                CadenaMensaje = sCadenaMensajes
            End Get
            Set(value As StringBuilder)
                sCadenaMensajes = value
            End Set
        End Property
#End Region
    End Module
End Namespace