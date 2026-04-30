

Imports System.IO
Imports System.Xml
Imports SAPbobsCOM
Imports SAPbouiCOM
Imports System.Reflection
Imports System.Threading

Namespace BXP
    Public Class Principal

#Region "Atributos"
        'Objetos SAP
        Private WithEvents sboApp As Application = Nothing
        Private sboDI As SAPbobsCOM.Company = Nothing

        'Enums
        Public Enum FormasMensajes
            CajaTexto = 0
            BarraEstado = 1
            Caja_y_Barra = 2
        End Enum
#End Region

#Region "Constructor"
        ''' <summary>
        ''' Constructor para manejar la conexión con SAP Business One e inicializar los datos del Add-On así como validar la estructura de base de datos
        ''' </summary>
        ''' <param name="sConString">Cadena de conexión ARD generado por SAP usada para autorizar la conexión</param>
        Public Sub New(sConString As String)

            Dim sError As String = String.Empty
            Dim sRutaAnexos As String

            Dim l_languageChosen As String = "es-MX"

            ' Code for CultureInfo
            Dim cultureInfo As System.Globalization.CultureInfo
            cultureInfo = New System.Globalization.CultureInfo(l_languageChosen)

            ' Code for Setting the CurrentCulture
            Thread.CurrentThread.CurrentCulture = cultureInfo
            Thread.CurrentThread.CurrentUICulture = cultureInfo



            Try
                'Inicializamos comunicación con SAP
                'If Not ConectarUI(sConString, sError) Then
                '    Funciones.Genericas.AgregaLogSinConexionSAP(sError, True)

                '    Exit Try
                'End If

                If Not ConectarDI(sError) Then
                    Throw New Exception(sError)

                    Exit Try
                End If

                MostrarMensaje("Conectando Invoice Manager", FormasMensajes.BarraEstado)

                MostrarMensaje("Obteniendo ruta para log", FormasMensajes.BarraEstado)

                sRutaAnexos = Funciones.Genericas.ObtenerDirectorioAccesoSAP(Me, Variables.Globales.ViasAcceso.Anexos, sError)

                MostrarMensaje("sRutaAnexos " + sRutaAnexos, FormasMensajes.BarraEstado)

                If sRutaAnexos = "E" Then
                    MostrarMensaje(sError, FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Error)

                    Exit Try
                ElseIf sRutaAnexos <> String.Empty Then
                    If Not Directory.Exists(String.Format("{0}BXP_INM_EventLogs", sRutaAnexos)) Then
                        Directory.CreateDirectory(String.Format("{0}BXP_INM_EventLogs", sRutaAnexos))
                    End If

                    Variables.Globales.RutaLog = String.Format("{0}BXP_INM_EventLogs\BXP_{1}{2}{3}_log.txt", sRutaAnexos, Date.Now.Year.ToString, Date.Now.Month.ToString, Date.Now.Day.ToString)
                Else
                    If Not Directory.Exists(String.Format("{0}BXP_INM_EventLogs", sRutaAnexos)) Then
                        Directory.CreateDirectory(String.Format("{0}\BXP_INM_EventLogs", Funciones.Genericas.DirectorioExe))
                    End If

                    Variables.Globales.RutaLog = String.Format("{0}\BXP_INM_EventLogs\BXP_{1}{2}{3}_{4}_log.txt", Funciones.Genericas.DirectorioExe, Date.Now.Year.ToString, Date.Now.Month.ToString, Date.Now.Day.ToString, sboApp.Company.DatabaseName.Trim)
                End If

                'Validamos si la sociedad tiene la licencia activa
                'MostrarMensaje("Validando licencia", FormasMensajes.BarraEstado)

                If Not Funciones.Genericas.ValidaLicencia(Me, sError) Then
                    MostrarMensaje(sError, FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Error)

                    Exit Try
                End If

                'Agregamos los filtros
                MostrarMensaje("Agregando filtros", FormasMensajes.BarraEstado)

                If Not CargaFiltros(sError) Then
                    MostrarMensaje(sError, FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Error)

                    Exit Try
                End If

                'Validamos si hay que actualizar la base de datos
                MostrarMensaje("Validando estructura de la sociedad", FormasMensajes.BarraEstado)

                If ActualizarEstructuraBD(sError) Then
                    'Hay que actualizar la sociedad
                    MostrarMensaje("Se debe actualizar la base de datos", FormasMensajes.BarraEstado)

                    If EjecutaActualizacionBD(sError) Then
                        'Si todo salió bien, actualizamos la versión en la tabla de configuración
                        If Not ActualizarRegistroVersion(sError) Then
                            MostrarMensaje(sError, FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Error)

                            Exit Try
                        End If

                        MostrarMensaje("Se actualizo la base de datos por favor reinicie SAP", FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Success)
                    Else
                        MostrarMensaje(sError, FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Error)

                        Exit Try
                    End If
                Else
                    If sError <> String.Empty Then
                        MostrarMensaje(sError, FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Error)

                        Exit Try
                    End If
                End If

                'Cargamos los menus
                MostrarMensaje("Cargando menús", FormasMensajes.BarraEstado)

                If Not CargaMenus(sError) Then
                    MostrarMensaje(sError, FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Error)

                    Exit Try
                End If

                'Validamos si el Add-On esta activo en la ventana de configuración
                If Not ValidaValoresDeVentanaConfiguracion(sError) Then
                    MostrarMensaje(sError, FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Error)

                    Exit Try
                End If

                If Variables.Globales.AddOnActivo Then
                    If Variables.Globales.LicenciaActiva Then
                        MostrarMensaje("Invoice Manager conectado y activo", FormasMensajes.BarraEstado)
                    Else
                        MostrarMensaje("Invoice Manager conectado sin licenciamiento", FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Warning)
                    End If
                Else
                    If Variables.Globales.LicenciaActiva Then
                        MostrarMensaje("Invoice Manager conectado pero inactivo, activelo desde la ventana de configuración", FormasMensajes.BarraEstado, BoStatusBarMessageType.smt_Warning)
                    Else
                        MostrarMensaje("Invoice Manager inactivo y sin licenciamiento", FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Warning)
                    End If
                End If
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                If IsNothing(sboApp) Then
                    Funciones.Genericas.AgregaLogSinConexionSAP(sError, True)
                Else
                    Funciones.Genericas.AgregaLog(sError, True)
                End If
            End Try
        End Sub
#End Region

#Region "Eventos"
        ''' <summary>
        ''' Método para cachar los eventos de tipo aplicación de SAP Business One
        ''' </summary>
        ''' <param name="EventType">Contiene el tipo de evento que se activo</param>
        Private Sub SBO_AppEvent(ByVal EventType As BoAppEventTypes) Handles sboApp.AppEvent

            Dim sError As String = String.Empty

            Try
                Select Case EventType
                    Case BoAppEventTypes.aet_ShutDown
                        Funciones.Genericas.AgregaLog("Se detecto un cierre inesperado de SAP, finalizando ejecutable del Add-On", True)

                        Process.GetCurrentProcess.Close()
                    Case BoAppEventTypes.aet_LanguageChanged
                        Funciones.Genericas.AgregaLog("Se detecto un cambio en el idioma de SAP, se debe reiniciar SAP, finalizando ejecutable del Add-On", True)

                        Process.GetCurrentProcess.Close()
                End Select
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                MostrarMensaje(sError, FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Error)
            End Try
        End Sub

        ''' <summary>
        ''' Método para cachar los eventos de tipo menú de SAP Business One
        ''' </summary>
        ''' <param name="pVal">Variable de tipo referencia que contiene la información del momento del evento y el ID del menú que lo activo</param>
        ''' <param name="BubbleEvent">Variable de tipo referencia para permitir o evitar que SAP procese el evento activado</param>
        Private Sub SBO_MenuEvent(ByRef pVal As MenuEvent, ByRef BubbleEvent As Boolean) Handles sboApp.MenuEvent

            Dim sError As String = String.Empty
            Dim oClase As Object

            Try
                If pVal.BeforeAction Then
                    Select Case pVal.MenuUID
                        'Ventana de configuración de Invoice Manager
                        Case "BXP_INM_CONFIG_MN"
                            If Variables.Globales.LicenciaActiva Then
                                oClase = New BXP.Configuracion

                                If Not CType(oClase, BXP.Configuracion).SBO_MenuEvent(Me, pVal, BubbleEvent) Then
                                    Exit Try
                                End If
                            End If
                        Case Else
                            'No hace nada
                    End Select
                Else
                    Select Case pVal.MenuUID
                        Case Else
                            'No hace nada
                    End Select
                End If
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                MostrarMensaje(sError, FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Error)
            End Try
        End Sub

        ''' <summary>
        ''' Método para cachar los eventos de tipo controles (botones, cajas de texto, etc.) de SAP Business One
        ''' </summary>
        ''' <param name="FormUID">Variable que contiene el ID único del form que activo el evento</param>
        ''' <param name="pVal">Variable de tipo referencia que contiene la información del momento y tipo del evento activado, así como el ID del controlador que lo activo</param>
        ''' <param name="BubbleEvent">Variable de tipo referencia para permitir o evitar que SAP procese el evento activado</param>
        'Private Sub SBO_ItemEvent(ByVal FormUID As String, ByRef pVal As ItemEvent, ByRef BubbleEvent As Boolean) Handles sboApp.ItemEvent

        '    Dim sError As String = String.Empty
        '    Dim oClase As Object

        '    Try
        '        Select Case pVal.FormTypeEx
        '            Case "BXP_INM_CONFIG_FM"
        '                oClase = New BXP.Configuracion

        '                If Not CType(oClase, BXP.Configuracion).ItemEvent(Me, FormUID, pVal, BubbleEvent) Then
        '                    Exit Try
        '                End If
        '            Case "133"  'Factura proveedor
        '                If Variables.Globales.LicenciaActiva AndAlso Variables.Globales.AddOnActivo Then
        '                    oClase = New SAP.SAP_FacturaDeudor

        '                    If Not CType(oClase, SAP.SAP_FacturaDeudor).ItemEvent(Me, FormUID, pVal, BubbleEvent) Then
        '                        Exit Try
        '                    End If
        '                End If
        '            Case "140"  'Entrega
        '                'If Variables.Globales.LicenciaActiva AndAlso Variables.Globales.AddOnActivo Then
        '                '    oClase = New SAP.SAP_Entrega

        '                '    If Not CType(oClase, SAP.SAP_Entrega).ItemEvent(Me, FormUID, pVal, BubbleEvent) Then
        '                '        Exit Try
        '                '    End If
        '                'End If
        '            Case "134"  'Datos maestros de socio de negocios
        '                If Variables.Globales.LicenciaActiva AndAlso Variables.Globales.AddOnActivo Then
        '                    oClase = New SAP.SAP_DatosMaestrosSocioNegocios

        '                    If Not CType(oClase, SAP.SAP_DatosMaestrosSocioNegocios).ItemEvent(Me, FormUID, pVal, BubbleEvent) Then
        '                        Exit Try
        '                    End If
        '                End If
        '            Case "150"  'Datos maestros de artículo
        '                If Variables.Globales.LicenciaActiva AndAlso Variables.Globales.AddOnActivo Then
        '                    oClase = New SAP.SAP_DatosMaestrosArticulo

        '                    If Not CType(oClase, SAP.SAP_DatosMaestrosArticulo).ItemEvent(Me, FormUID, pVal, BubbleEvent) Then
        '                        Exit Try
        '                    End If
        '                End If
        '            Case "170"  'Pagos recibidos
        '                If Variables.Globales.LicenciaActiva AndAlso Variables.Globales.AddOnActivo Then
        '                    oClase = New SAP.SAP_PagosRecibidos

        '                    If Not CType(oClase, SAP.SAP_PagosRecibidos).ItemEvent(Me, FormUID, pVal, BubbleEvent) Then
        '                        Exit Try
        '                    End If
        '                End If
        '            Case "179"  'Nota de crédito de cliente
        '                If Variables.Globales.LicenciaActiva AndAlso Variables.Globales.AddOnActivo Then
        '                    oClase = New SAP.SAP_NotaCreditoCliente

        '                    If Not CType(oClase, SAP.SAP_NotaCreditoCliente).ItemEvent(Me, FormUID, pVal, BubbleEvent) Then
        '                        Exit Try
        '                    End If
        '                End If
        '            Case "60712"  'Códigos fiscales definición
        '                If Variables.Globales.LicenciaActiva AndAlso Variables.Globales.AddOnActivo Then
        '                    oClase = New SAP.SAP_CodigosFiscalesDefiniciones

        '                    If Not CType(oClase, SAP.SAP_CodigosFiscalesDefiniciones).ItemEvent(Me, FormUID, pVal, BubbleEvent) Then
        '                        Exit Try
        '                    End If
        '                End If
        '            Case "13000005"  'Unidad de medida definición
        '                If Variables.Globales.LicenciaActiva AndAlso Variables.Globales.AddOnActivo Then
        '                    oClase = New SAP.SAP_UnidadDeMedidaDefinicion

        '                    If Not CType(oClase, SAP.SAP_UnidadDeMedidaDefinicion).ItemEvent(Me, FormUID, pVal, BubbleEvent) Then
        '                        Exit Try
        '                    End If
        '                End If
        '            Case "BXP_INM_CFDI_FM"
        '                oClase = New BXP.CFDI

        '                If Not CType(oClase, BXP.CFDI).ItemEvent(Me, FormUID, pVal, BubbleEvent) Then
        '                    Exit Try
        '                End If
        '            Case "60091"  'Factura proveedor
        '                If Variables.Globales.LicenciaActiva AndAlso Variables.Globales.AddOnActivo Then
        '                    oClase = New SAP.SAP_FacturaReserva

        '                    If Not CType(oClase, SAP.SAP_FacturaReserva).ItemEvent(Me, FormUID, pVal, BubbleEvent) Then
        '                        Exit Try
        '                    End If
        '                End If
        '            Case Else
        '                'No hace nada
        '        End Select
        '    Catch ex As Exception
        '        If sError = String.Empty Then
        '            sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
        '        Else
        '            sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
        '        End If

        '        MostrarMensaje(sError, FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Error)
        '    End Try
        'End Sub

        'Private Sub SBO_FormDataEvent(ByRef BusinessObjectInfo As BusinessObjectInfo, ByRef BubbleEvent As Boolean) Handles sboApp.FormDataEvent
        '    Dim sError As String = String.Empty
        '    Dim oClase As Object

        '    Try
        '        Select Case BusinessObjectInfo.FormTypeEx
        '            Case "133"  'Factura de deudor
        '                If Variables.Globales.LicenciaActiva AndAlso Variables.Globales.AddOnActivo Then
        '                    oClase = New SAP.SAP_FacturaDeudor

        '                    If Not CType(oClase, SAP.SAP_FacturaDeudor).FormDataEvent(Me, BusinessObjectInfo, BubbleEvent) Then
        '                        Exit Try
        '                    End If
        '                End If
        '            Case "140"  'Entrega
        '                'If Variables.Globales.LicenciaActiva AndAlso Variables.Globales.AddOnActivo Then
        '                '    oClase = New SAP.SAP_Entrega

        '                '    If Not CType(oClase, SAP.SAP_Entrega).FormDataEvent(Me, BusinessObjectInfo, BubbleEvent) Then
        '                '        Exit Try
        '                '    End If
        '                'End If
        '            Case "60091"  'Factura de reserva
        '                If Variables.Globales.LicenciaActiva AndAlso Variables.Globales.AddOnActivo Then
        '                    oClase = New SAP.SAP_FacturaReserva

        '                    If Not CType(oClase, SAP.SAP_FacturaReserva).FormDataEvent(Me, BusinessObjectInfo, BubbleEvent) Then
        '                        Exit Try
        '                    End If
        '                End If
        '            Case "170"  'Pagos recibidos
        '                If Variables.Globales.LicenciaActiva AndAlso Variables.Globales.AddOnActivo Then
        '                    oClase = New SAP.SAP_PagosRecibidos

        '                    If Not CType(oClase, SAP.SAP_PagosRecibidos).FormDataEvent(Me, BusinessObjectInfo, BubbleEvent) Then
        '                        Exit Try
        '                    End If
        '                End If
        '            Case "179"  'Nota de crédito de cliente
        '                If Variables.Globales.LicenciaActiva AndAlso Variables.Globales.AddOnActivo Then
        '                    oClase = New SAP.SAP_NotaCreditoCliente

        '                    If Not CType(oClase, SAP.SAP_NotaCreditoCliente).FormDataEvent(Me, BusinessObjectInfo, BubbleEvent) Then
        '                        Exit Try
        '                    End If
        '                End If
        '            Case Else
        '                'No hace nada
        '        End Select
        '    Catch ex As Exception
        '        If sError = String.Empty Then
        '            sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
        '        Else
        '            sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
        '        End If

        '        MostrarMensaje(sError, FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Error)
        '    End Try
        'End Sub
#End Region

#Region "Métodos"
        ''' <summary>
        ''' Función para conectar la aplicación a SAP por UI API
        ''' </summary>
        ''' <param name="sCadenaConexion">String con la cadena ARD generada por SAP para autorizar la conexión</param>
        ''' <param name="sError">Variable por referencia donde se guarda el error si es que se genero alguno</param>
        ''' <returns>True si la conexión se realizo con éxito, false si hubo algún problema</returns>
        Private Function ConectarUI(ByVal sCadenaConexion As String, ByRef sError As String) As Boolean

            Dim sboGui As SboGuiApi

            Try
                sboGui = New SboGuiApi

                sboGui.Connect(sCadenaConexion)

                sboApp = sboGui.GetApplication()

                Return True
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                Return False
            End Try
        End Function

        ''' <summary>
        ''' Función para recuperar la conexión DI API a través ed la conexión UI a SAP
        ''' </summary>
        ''' <param name="sError">Variable por referencia donde se guarda el error si es que se genero alguno</param>
        ''' <returns>True si la conexión se realizo con éxito, false si hubo algún problema</returns>
        Private Function ConectarDI(ByRef sError As String) As Boolean

            Try
                sboDI = sboApp.Company.GetDICompany()

                Return True
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                Return False
            End Try
        End Function

        ''' <summary>
        ''' Método para mandar un mensaje por caja de texto, barra de estado o ambos en SAP Business One
        ''' </summary>
        ''' <param name="sTexto">Texto que se va a mostrar</param>
        ''' <param name="eFormaMensaje">Enum que indica de que manera se va a mostrar el mensaje</param>
        ''' <param name="eTipoMensaje">Enum para indicar si el mensaje es de tipo error, advertencia o ninguno, si es de tipo error siempre se va a agregar el error al log</param>
        ''' <param name="eTiempo">Enum que indica cuanto tiempo se va a mostrar el mensaje en la barra de estado</param>
        Public Sub MostrarMensaje(ByVal sTexto As String, ByVal eFormaMensaje As FormasMensajes, Optional ByVal eTipoMensaje As BoStatusBarMessageType = BoStatusBarMessageType.smt_Success, Optional ByVal eTiempo As BoMessageTime = BoMessageTime.bmt_Short)
            Try
                '    'Mostramos el mensaje
                '    Select Case eFormaMensaje
                '        Case FormasMensajes.CajaTexto
                '            sboApp.MessageBox(sTexto)
                '        Case FormasMensajes.BarraEstado
                '            sboApp.StatusBar.SetText(sTexto, eTiempo, eTipoMensaje)
                '        Case FormasMensajes.Caja_y_Barra
                '            sboApp.StatusBar.SetText(sTexto, eTiempo, eTipoMensaje)
                '            sboApp.MessageBox(sTexto)
                '    End Select

                '    'Si es error lo agregamos al log
                '    If eTipoMensaje = BoStatusBarMessageType.smt_Error Then
                '        Funciones.Genericas.AgregaLog(sTexto, True)
                '    End If


                Dim vLog As New Log


                Select Case eFormaMensaje
                    Case FormasMensajes.CajaTexto
                        'sboApp.MessageBox(sTexto)
                        vLog.EscribirErrores(sTexto)

                    Case FormasMensajes.BarraEstado
                        'sboApp.StatusBar.SetText(sTexto, eTiempo, eTipoMensaje)
                        vLog.EscribirErrores(sTexto)
                    Case FormasMensajes.Caja_y_Barra
                        'sboApp.StatusBar.SetText(sTexto, eTiempo, eTipoMensaje)
                        vLog.EscribirErrores(sTexto)
                        'sboApp.MessageBox(sTexto)
                End Select

            Catch ex As Exception
                '    Funciones.Genericas.AgregaLog(String.Format("{0}: Error al reportar ({1}) - Mensaje a reportar: {2}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message, sTexto), True)
            End Try
        End Sub

        ''' <summary>
        ''' Función para validar si la estructura de la base de datos de la sociedad esta actualizada
        ''' </summary>
        ''' <param name="sError">Variable por referencia donde se guarda el error si es que se genero alguno</param>
        ''' <returns>Regresa true si la sociedad se debe actualizar, devuelve false si la sociedad esta actualizada o hubo un error al validar</returns>
        Private Function ActualizarEstructuraBD(ByRef sError As String) As Boolean

            Dim sQuery As String
            Dim sboConsulta As Recordset
            Try
                'Validamos si existe la tabla de configuración
                If Funciones.Genericas.ExisteTablaUsuario(Me, "BXP_INM_CONFIG") Then
                    '' Validamos si la versión es la misma que la del ensamblado

                    'Obtenemos la consulta
                    Select Case sboDI.DbServerType
                        Case BoDataServerTypes.dst_HANADB
                            sQuery = Funciones.Genericas.LeerEmbebido(Me, "BXP_Hana_ObtenerVersionAddOn.sql")
                        Case Else
                            sQuery = String.Empty   'Agregar consulta SQL
                    End Select

                    'Ejecutamos la consulta
                    sboConsulta = sboDI.GetBusinessObject(BoObjectTypes.BoRecordset)

                    sboConsulta.DoQuery(sQuery)

                    'Revisamos el resultado
                    If sboConsulta.RecordCount = 0 Then
                        Throw New Exception("Error al consultar la versión instalada del Add-On, contactar a desarrollo")
                    Else
                        If sboConsulta.Fields.Item("VERSION").Value.ToString.Trim <> CType(Me.GetType().Assembly, Assembly).GetName().Version().ToString.Trim Then
                            Return True
                        Else
                            MostrarMensaje("La sociedad se encuentra actualizada", FormasMensajes.BarraEstado, BoStatusBarMessageType.smt_Success)

                            Return False
                        End If
                    End If
                Else
                    Return True
                End If
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                Return False
            End Try
        End Function

        ''' <summary>
        ''' Función para crear tablas de usuario, campos de usuario y UDOs a través de un XML
        ''' </summary>
        ''' <param name="sNombreXML">Nombre del archivo incrustado de la tabla, campos o UDO que se quieren agregar</param>
        ''' <param name="sError">Variable por referencia donde se guarda el error si es que se genero alguno</param>
        ''' <returns>Regresa true si la instalación o actualización fue un éxito, false si hubo algún error</returns>
        Private Function CreaActualizaTablasCamposUsuario(ByVal sNombreXML As String, ByRef sError As String) As Boolean

            Dim sMensajeAux As String
            Dim sDescripcionErrorSAP As String = String.Empty
            Dim iCodigoErrorSAP As Integer
            Dim xmlDoc As XmlDocument
            Dim xmlElementos As XmlNodeList
            Dim xmlComponente As XmlNode
            Dim xmlContenidos As XmlNodeList
            Dim xmlContenidosChT As XmlNodeList
            Dim xmlContenidosFndC As XmlNodeList
            Dim xmlContenidosFrmC As XmlNodeList
            Dim xmlContenidosEFC As XmlNodeList
            Dim xmlContenidoValoresValidos As XmlNodeList
            Dim utTablasUsuarioMD As UserTablesMD = Nothing
            Dim ufCamposUsuarioMD As UserFieldsMD = Nothing
            Dim uoUDOMD As UserObjectsMD = Nothing

            Try
                'Recuperamos la información del XML
                xmlDoc = New XmlDocument
                xmlDoc.LoadXml(Funciones.Genericas.LeerEmbebido(Me, sNombreXML))

                'Obtenemos cada elemnto que se va a agregar
                xmlElementos = xmlDoc.GetElementsByTagName("BO")

                For Each xmlElemento As XmlNode In xmlElementos
                    'Obtenemos el primer elemento hijo para saber si se refiere a tabla, campo o UDO
                    xmlComponente = xmlElemento.FirstChild

                    Select Case xmlComponente.Name
                        Case "UserTablesMD"
                            'Obtenemos el Row
                            xmlContenidos = xmlComponente.ChildNodes

                            For Each xmlContenido As XmlNode In xmlContenidos
                                sMensajeAux = String.Empty
                                sMensajeAux = "tabla de usuario"

                                'Si no contiene nombre de tabla se ignora el nodo
                                If xmlContenido.Item("TableName").InnerText.Trim = String.Empty Then
                                    Continue For
                                End If

                                'Comenzamos a leer los datos para la tabla
                                sMensajeAux = String.Format("{0} - {1}", sMensajeAux, xmlContenido.Item("TableName").InnerText.Trim)

                                'Validamos,  si ya existe no la agregamos
                                If Funciones.Genericas.ExisteTablaUsuario(Me, xmlContenido.Item("TableName").InnerText.Trim) Then
                                    Continue For
                                End If

                                utTablasUsuarioMD = sboDI.GetBusinessObject(BoObjectTypes.oUserTables)



                                utTablasUsuarioMD.TableName = xmlContenido.Item("TableName").InnerText.Trim
                                utTablasUsuarioMD.TableDescription = xmlContenido.Item("TableDescription").InnerText.Trim
                                utTablasUsuarioMD.TableType = DirectCast([Enum].Parse(GetType(BoUTBTableType), xmlContenido.Item("TableType").InnerText.Trim), BoUTBTableType)
                                utTablasUsuarioMD.Archivable = DirectCast([Enum].Parse(GetType(BoYesNoEnum), xmlContenido.Item("Archivable").InnerText.Trim), BoYesNoEnum)

                                'Agregamos la tabla
                                If utTablasUsuarioMD.Add() <> 0 Then
                                    sboDI.GetLastError(iCodigoErrorSAP, sDescripcionErrorSAP)

                                    sError = String.Format("Ocurrió un error al crear {0}: ({1}) {2}", sMensajeAux, iCodigoErrorSAP.ToString, sDescripcionErrorSAP.Trim)
                                    Return False
                                Else
                                    MostrarMensaje(String.Format("Se creó exitosamente {0}", sMensajeAux), FormasMensajes.BarraEstado, BoStatusBarMessageType.smt_Success)
                                End If

                                Funciones.Genericas.LiberaObjeto(Me, utTablasUsuarioMD)
                            Next
                        Case "UserFieldsMD"
                            'Obtenemos el Row
                            xmlContenidos = xmlComponente.ChildNodes

                            For Each xmlContenido As XmlNode In xmlContenidos
                                sMensajeAux = String.Empty
                                sMensajeAux = "campo de usuario"

                                'Si no contiene nombre del campo o tabla se ignora el nodo
                                If xmlContenido.Item("TableName").InnerText.Trim = String.Empty OrElse
                                   xmlContenido.Item("Name").InnerText.Trim = String.Empty Then

                                    Continue For
                                End If

                                'Comenzamos a leer los datos para el campo
                                sMensajeAux = String.Format("{0} - {1}", sMensajeAux, xmlContenido.Item("Name").InnerText.Trim)

                                'Validamos,  si ya existe no lo agregamos
                                If Funciones.Genericas.ExisteCampoUsuario(Me, xmlContenido.Item("Name").InnerText.Trim, xmlContenido.Item("TableName").InnerText.Trim) Then
                                    Continue For
                                End If

                                MostrarMensaje("Name" + xmlContenido.Item("Name").InnerText.Trim, FormasMensajes.BarraEstado)
                                MostrarMensaje("Description" + xmlContenido.Item("Description").InnerText.Trim, FormasMensajes.BarraEstado)

                                ufCamposUsuarioMD = sboDI.GetBusinessObject(BoObjectTypes.oUserFields)

                                ufCamposUsuarioMD.TableName = xmlContenido.Item("TableName").InnerText.Trim
                                ufCamposUsuarioMD.Name = xmlContenido.Item("Name").InnerText.Trim
                                ufCamposUsuarioMD.Description = xmlContenido.Item("Description").InnerText.Trim
                                ufCamposUsuarioMD.Type = DirectCast([Enum].Parse(GetType(BoFieldTypes), xmlContenido.Item("Type").InnerText.Trim), BoFieldTypes)

                                If xmlContenido.Item("SubType").InnerText.Trim <> String.Empty Then
                                    ufCamposUsuarioMD.SubType = DirectCast([Enum].Parse(GetType(BoFldSubTypes), xmlContenido.Item("SubType").InnerText.Trim), BoFldSubTypes)
                                Else
                                    ufCamposUsuarioMD.SubType = BoFldSubTypes.st_None
                                End If

                                If xmlContenido.Item("EditSize").InnerText.Trim <> String.Empty Then
                                    ufCamposUsuarioMD.EditSize = CInt(xmlContenido.Item("EditSize").InnerText.Trim)
                                End If

                                ufCamposUsuarioMD.Mandatory = DirectCast([Enum].Parse(GetType(BoYesNoEnum), xmlContenido.Item("Mandatory").InnerText.Trim), BoYesNoEnum)
                                ufCamposUsuarioMD.DefaultValue = xmlContenido.Item("DefaultValue").InnerText.Trim

                                'Valores validos
                                xmlContenidoValoresValidos = xmlContenido.Item("ValidValues").ChildNodes()

                                For Each xmlContenidoValorValido As XmlNode In xmlContenidoValoresValidos
                                    If xmlContenidoValorValido.Item("Value").InnerText.Trim <> String.Empty Then
                                        ufCamposUsuarioMD.ValidValues.Value = xmlContenidoValorValido.Item("Value").InnerText.Trim
                                        ufCamposUsuarioMD.ValidValues.Description = xmlContenidoValorValido.Item("Description").InnerText.Trim

                                        ufCamposUsuarioMD.ValidValues.Add()
                                    End If
                                Next

                                'Agregamos el campo
                                If ufCamposUsuarioMD.Add() <> 0 Then
                                    sboDI.GetLastError(iCodigoErrorSAP, sDescripcionErrorSAP)

                                    sError = String.Format("Ocurrió un error al crear {0}: ({1}) {2}", sMensajeAux, iCodigoErrorSAP.ToString, sDescripcionErrorSAP.Trim)
                                    Return False
                                Else
                                    MostrarMensaje(String.Format("Se creó exitosamente {0}", sMensajeAux), FormasMensajes.BarraEstado, BoStatusBarMessageType.smt_Success)
                                End If

                                Funciones.Genericas.LiberaObjeto(Me, ufCamposUsuarioMD)
                            Next
                        Case "UserObjectsMD"
                            'Obtenemos el Row
                            xmlContenidos = xmlComponente.ChildNodes

                            For Each xmlContenido As XmlNode In xmlContenidos
                                sMensajeAux = String.Empty
                                sMensajeAux = "UDO"

                                'Si no contiene nombre del UDO o tabla padre se ignora el nodo
                                If xmlContenido.Item("Code").InnerText.Trim = String.Empty OrElse
                                   xmlContenido.Item("TableName").InnerText.Trim = String.Empty Then

                                    Continue For
                                End If

                                'Validamos,  si ya existe no lo agregamos
                                If Funciones.Genericas.ExisteUDO(Me, xmlContenido.Item("Code").InnerText.Trim) Then
                                    Continue For
                                End If

                                uoUDOMD = sboDI.GetBusinessObject(BoObjectTypes.oUserObjectsMD)

                                uoUDOMD.Code = xmlContenido.Item("Code").InnerText.Trim
                                uoUDOMD.Name = xmlContenido.Item("Name").InnerText.Trim
                                uoUDOMD.TableName = xmlContenido.Item("TableName").InnerText.Trim
                                uoUDOMD.ObjectType = DirectCast([Enum].Parse(GetType(BoUDOObjType), xmlContenido.Item("ObjectType").InnerText.Trim), BoUDOObjType)
                                uoUDOMD.UseUniqueFormType = DirectCast([Enum].Parse(GetType(BoYesNoEnum), xmlContenido.Item("UseUniqueFormType").InnerText.Trim), BoYesNoEnum)
                                uoUDOMD.CanDelete = DirectCast([Enum].Parse(GetType(BoYesNoEnum), xmlContenido.Item("CanDelete").InnerText.Trim), BoYesNoEnum)
                                uoUDOMD.CanClose = DirectCast([Enum].Parse(GetType(BoYesNoEnum), xmlContenido.Item("CanClose").InnerText.Trim), BoYesNoEnum)
                                uoUDOMD.CanCancel = DirectCast([Enum].Parse(GetType(BoYesNoEnum), xmlContenido.Item("CanCancel").InnerText.Trim), BoYesNoEnum)
                                uoUDOMD.CanLog = DirectCast([Enum].Parse(GetType(BoYesNoEnum), xmlContenido.Item("CanLog").InnerText.Trim), BoYesNoEnum)
                                uoUDOMD.LogTableName = xmlContenido.Item("LogTableName").InnerText.Trim
                                uoUDOMD.CanCreateDefaultForm = DirectCast([Enum].Parse(GetType(BoYesNoEnum), xmlContenido.Item("CanCreateDefaultForm").InnerText.Trim), BoYesNoEnum)
                                uoUDOMD.ManageSeries = DirectCast([Enum].Parse(GetType(BoYesNoEnum), xmlContenido.Item("ManageSeries").InnerText.Trim), BoYesNoEnum)
                                uoUDOMD.CanFind = DirectCast([Enum].Parse(GetType(BoYesNoEnum), xmlContenido.Item("CanFind").InnerText.Trim), BoYesNoEnum)
                                uoUDOMD.MenuItem = DirectCast([Enum].Parse(GetType(BoYesNoEnum), xmlContenido.Item("MenuItem").InnerText.Trim), BoYesNoEnum)

                                If xmlContenido.Item("FatherMenuID").InnerText.Trim <> String.Empty Then
                                    uoUDOMD.FatherMenuID = CInt(xmlContenido.Item("FatherMenuID").InnerText.Trim)
                                End If

                                uoUDOMD.MenuUID = xmlContenido.Item("MenuUID").InnerText.Trim
                                uoUDOMD.MenuCaption = xmlContenido.Item("MenuCaption").InnerText.Trim

                                If xmlContenido.Item("Position").InnerText.Trim <> String.Empty Then
                                    uoUDOMD.Position = CInt(xmlContenido.Item("Position").InnerText.Trim)
                                End If

                                uoUDOMD.CanApprove = DirectCast([Enum].Parse(GetType(BoYesNoEnum), xmlContenido.Item("CanApprove").InnerText.Trim), BoYesNoEnum)
                                uoUDOMD.CanArchive = DirectCast([Enum].Parse(GetType(BoYesNoEnum), xmlContenido.Item("CanArchive").InnerText.Trim), BoYesNoEnum)
                                uoUDOMD.EnableEnhancedForm = DirectCast([Enum].Parse(GetType(BoYesNoEnum), xmlContenido.Item("EnableEnhancedForm").InnerText.Trim), BoYesNoEnum)
                                uoUDOMD.RebuildEnhancedForm = DirectCast([Enum].Parse(GetType(BoYesNoEnum), xmlContenido.Item("RebuildEnhancedForm").InnerText.Trim), BoYesNoEnum)
                                uoUDOMD.ExtensionName = xmlContenido.Item("ExtensionName").InnerText.Trim
                                uoUDOMD.CanYearTransfer = DirectCast([Enum].Parse(GetType(BoYesNoEnum), xmlContenido.Item("RebuildEnhancedForm").InnerText.Trim), BoYesNoEnum)
                                uoUDOMD.OverwriteDllfile = DirectCast([Enum].Parse(GetType(BoYesNoEnum), xmlContenido.Item("OverwriteDllfile").InnerText.Trim), BoYesNoEnum)

                                'Obtenemos el nodo de child tables
                                xmlContenidosChT = xmlDoc.SelectSingleNode("//UserObjectMD_ChildTables").ChildNodes()

                                For Each xmlContenidoChT As XmlNode In xmlContenidosChT
                                    If xmlContenidoChT.Item("TableName").InnerText.Trim = String.Empty Then
                                        Continue For
                                    End If

                                    'Comenzamos a agregar los datos
                                    uoUDOMD.ChildTables.TableName = xmlContenidoChT.Item("TableName").InnerText.Trim
                                    uoUDOMD.ChildTables.ObjectName = xmlContenidoChT.Item("ObjectName").InnerText.Trim
                                    uoUDOMD.ChildTables.LogTableName = xmlContenidoChT.Item("LogTableName").InnerText.Trim

                                    uoUDOMD.ChildTables.Add()
                                Next

                                'Obtenemos el nodo de find columns
                                xmlContenidosFndC = xmlDoc.SelectSingleNode("//UserObjectMD_FindColumns").ChildNodes()

                                For Each xmlContenidoFndC As XmlNode In xmlContenidosFndC
                                    If xmlContenidoFndC.Item("ColumnAlias").InnerText.Trim = String.Empty Then
                                        Continue For
                                    End If

                                    'Comenzamos a agregar los datos
                                    uoUDOMD.FindColumns.ColumnAlias = xmlContenidoFndC.Item("ColumnAlias").InnerText.Trim
                                    uoUDOMD.FindColumns.ColumnDescription = xmlContenidoFndC.Item("ColumnDescription").InnerText.Trim

                                    uoUDOMD.FindColumns.Add()
                                Next

                                'Obtenemos el nodo de form columns
                                xmlContenidosFrmC = xmlDoc.SelectSingleNode("//UserObjectMD_FormColumns").ChildNodes()

                                For Each xmlContenidoFrmC As XmlNode In xmlContenidosFrmC
                                    If xmlContenidoFrmC.Item("FormColumnAlias").InnerText.Trim = String.Empty Then
                                        Continue For
                                    End If

                                    'Comenzamos a agregar los datos
                                    uoUDOMD.FormColumns.Editable = DirectCast([Enum].Parse(GetType(BoYesNoEnum), xmlContenidoFrmC.Item("Editable").InnerText.Trim), BoYesNoEnum)
                                    uoUDOMD.FormColumns.FormColumnAlias = xmlContenidoFrmC.Item("FormColumnAlias").InnerText.Trim
                                    uoUDOMD.FormColumns.FormColumnDescription = xmlContenidoFrmC.Item("FormColumnDescription").InnerText.Trim

                                    If xmlContenidoFrmC.Item("SonNumber").InnerText.Trim <> String.Empty Then
                                        uoUDOMD.FormColumns.SonNumber = CInt(xmlContenidoFrmC.Item("SonNumber").InnerText.Trim)
                                    End If

                                    uoUDOMD.FormColumns.Add()
                                Next

                                'Obtenemos el nodo de enhanced form columns
                                xmlContenidosEFC = xmlDoc.SelectSingleNode("//UserObjectMD_EnhancedFormColumns").ChildNodes()

                                For Each xmlContenidoEFC As XmlNode In xmlContenidosEFC
                                    If xmlContenidoEFC.Item("ColumnAlias").InnerText.Trim = String.Empty Then
                                        Continue For
                                    End If

                                    'Comenzamos a agregar los datos
                                    If xmlContenidoEFC.Item("ChildNumber").InnerText.Trim <> String.Empty Then
                                        uoUDOMD.EnhancedFormColumns.ChildNumber = CInt(xmlContenidoEFC.Item("ChildNumber").InnerText.Trim)
                                    End If

                                    uoUDOMD.EnhancedFormColumns.ColumnAlias = xmlContenidoEFC.Item("ColumnAlias").InnerText.Trim
                                    uoUDOMD.EnhancedFormColumns.ColumnDescription = xmlContenidoEFC.Item("ColumnDescription").InnerText.Trim
                                    uoUDOMD.EnhancedFormColumns.ColumnIsUsed = DirectCast([Enum].Parse(GetType(BoYesNoEnum), xmlContenidoEFC.Item("ColumnIsUsed").InnerText.Trim), BoYesNoEnum)
                                    uoUDOMD.EnhancedFormColumns.Editable = DirectCast([Enum].Parse(GetType(BoYesNoEnum), xmlContenidoEFC.Item("Editable").InnerText.Trim), BoYesNoEnum)

                                    uoUDOMD.EnhancedFormColumns.Add()
                                Next

                                'Agregamos el UDO
                                If uoUDOMD.Add() <> 0 Then
                                    sboDI.GetLastError(iCodigoErrorSAP, sDescripcionErrorSAP)

                                    sError = String.Format("Ocurrió un error al crear {0}: ({1}) {2}", sMensajeAux, iCodigoErrorSAP.ToString, sDescripcionErrorSAP.Trim)
                                    Return False
                                Else
                                    MostrarMensaje(String.Format("Se creó exitosamente {0}", sMensajeAux), FormasMensajes.BarraEstado, BoStatusBarMessageType.smt_Success)
                                End If

                                Funciones.Genericas.LiberaObjeto(Me, uoUDOMD)
                            Next
                    End Select
                Next

                Return True
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                Return False
            Finally
                Funciones.Genericas.LiberaObjeto(Me, utTablasUsuarioMD)
                Funciones.Genericas.LiberaObjeto(Me, ufCamposUsuarioMD)
                Funciones.Genericas.LiberaObjeto(Me, uoUDOMD)
            End Try
        End Function

        ''' <summary>
        ''' Función para validar si existe el registro de configuración, de no existir crea el registro por defecto
        ''' </summary>
        ''' <param name="sError">Variable por referencia donde se guarda el error si es que se genero alguno</param>
        ''' <returns>Regresa false si hubo algún error, true si el registro ya existe o si se creo exitosamente</returns>
        Private Function ValidaRegistroConf(ByRef sError As String) As Boolean

            Dim sQuery As String
            Dim sboConsulta As Recordset = Nothing
            Dim sboServicioCmpn As CompanyService = Nothing
            Dim sboServicioGnrl As GeneralService = Nothing
            Dim sboData As GeneralData = Nothing
            Dim sboParametrosGnrls As GeneralDataParams = Nothing

            Try
                'Validamos si esta el registro CON
                Select Case sboDI.DbServerType
                    Case BoDataServerTypes.dst_HANADB
                        sQuery = Funciones.Genericas.LeerEmbebido(Me, "BXP_Hana_ExisteRegistroConfig.sql")
                    Case Else
                        sQuery = String.Empty   'Agregar consulta SQL
                End Select

                sboConsulta = sboDI.GetBusinessObject(BoObjectTypes.BoRecordset)

                sboConsulta.DoQuery(sQuery)

                If sboConsulta.RecordCount = 0 Then
                    Throw New Exception("Error al correr la consulta para revisar el registro de configuración, contacte a desarrollo")
                Else
                    If CInt(sboConsulta.Fields.Item("EXISTE").Value.ToString.Trim) > 0 Then
                        Return True
                    End If
                End If

                Funciones.Genericas.LiberaObjeto(Me, sboConsulta)

                'Obtenemos el company service
                sboServicioCmpn = sboDI.GetCompanyService()

                'Obtenemos el UDO mediante el Code
                sboServicioGnrl = sboServicioCmpn.GetGeneralService("BXP_INM_CONFIG_UDO")

                'Creamos el registro para la nueva instalación
                sboData = sboServicioGnrl.GetDataInterface(GeneralServiceDataInterfaces.gsGeneralData)

                sboData.SetProperty("Code", "CON")
                sboData.SetProperty("Name", "CON")
                sboData.SetProperty("U_BXP_INM_VERS", CType(Me.GetType().Assembly, Assembly).GetName().Version().ToString.Trim)
                sboData.SetProperty("U_BXP_INM_ACTV", "Y")
                sboData.SetProperty("U_BXP_INM_MODT", "T")
                sboData.SetProperty("U_BXP_INM_AUTO", "Y")
                sboData.SetProperty("U_BXP_INM_TPAC", "EDICOM")
                sboData.SetProperty("U_BXP_INM_FACR", "EA")

                'Agregamos el registro
                sboParametrosGnrls = sboServicioGnrl.Add(sboData)

                Return True
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                Return False
            Finally
                Funciones.Genericas.LiberaObjeto(Me, sboConsulta)
                Funciones.Genericas.LiberaObjeto(Me, sboServicioCmpn)
                Funciones.Genericas.LiberaObjeto(Me, sboServicioGnrl)
                Funciones.Genericas.LiberaObjeto(Me, sboData)
                Funciones.Genericas.LiberaObjeto(Me, sboParametrosGnrls)
            End Try
        End Function

        ''' <summary>
        ''' Función para actualizar la versión en el registro de congfiguración para mantener control de cuando se debe actualizar la BD
        ''' </summary>
        ''' <param name="sError">Variable por referencia donde se guarda el error si es que se genero alguno</param>
        ''' <returns>Regresa true si se actualizo correctamente, false si hubo algún error</returns>
        Private Function ActualizarRegistroVersion(ByRef sError As String) As Boolean

            Dim sboServicioCmpn As CompanyService = Nothing
            Dim sboServicioGnrl As GeneralService = Nothing
            Dim sboData As GeneralData = Nothing
            Dim sboParametrosGnrls As GeneralDataParams = Nothing

            Try
                'Obtenemos el company service
                sboServicioCmpn = sboDI.GetCompanyService()

                'Obtenemos el UDO mediante el Code
                sboServicioGnrl = sboServicioCmpn.GetGeneralService("BXP_INM_CONFIG_UDO")

                'Inicializamos parametros para buscar el registro
                sboParametrosGnrls = sboServicioGnrl.GetDataInterface(GeneralServiceDataInterfaces.gsGeneralDataParams)
                sboParametrosGnrls.SetProperty("Code", "CON")

                'Obtenemos el registro de configuración
                sboData = sboServicioGnrl.GetByParams(sboParametrosGnrls)

                'Validamos, si se encontro lo actualizamos, si no, mandamos error
                If Not IsNothing(sboData) Then
                    'Actualizamos el registro
                    sboData.SetProperty("U_BXP_INM_VERS", CType(Me.GetType().Assembly, Assembly).GetName().Version().ToString.Trim)

                    sboServicioGnrl.Update(sboData)
                Else
                    Throw New Exception("Ocurrió un error al obtener el registro de configuración para actualizar la versión, contacte a desarrollo")
                End If

                Return True
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                Return False
            Finally
                Funciones.Genericas.LiberaObjeto(Me, sboServicioCmpn)
                Funciones.Genericas.LiberaObjeto(Me, sboServicioGnrl)
                Funciones.Genericas.LiberaObjeto(Me, sboData)
                Funciones.Genericas.LiberaObjeto(Me, sboParametrosGnrls)
            End Try
        End Function

        ''' <summary>
        ''' Función para ejecutar la actualización o creación de tablas, campos, procediminetos, vistas, UDOs y autorizaciones
        ''' </summary>
        ''' <param name="sError">Variable por referencia donde se guarda el error si es que se genero alguno</param>
        ''' <returns>Regresa true si se actualizó correctamente la sociedad, false si hubo algún error</returns>
        Public Function EjecutaActualizacionBD(ByRef sError As String) As Boolean
            Try
                'Actualizamos o creamos tabla de configuración
                If Not CreaActualizaTablasCamposUsuario("BXP_INM_CONFIG_BD.xml", sError) Then
                    Return False
                End If

                'Validamos que exista el regstro de configuración, si no existe quiere decir que es una instalación nueva y se va a crear el registro inicial
                If Not ValidaRegistroConf(sError) Then
                    Return False
                End If

                'Actualizamos o creamos tabla OINV
                If Not CreaActualizaTablasCamposUsuario("OINV_BD.xml", sError) Then
                    Return False
                End If

                If Not CreaActualizaTablasCamposUsuario("INV1_BD.xml", sError) Then
                    Return False
                End If

                If sboDI.Version < 930000 Then
                    'Actualizamos o creamos tabla INV21
                    If Not CreaActualizaTablasCamposUsuario("INV21_BD.xml", sError) Then
                        Return False
                    End If
                End If

                'Actualizamos o creamos tabla ODPI
                If Not CreaActualizaTablasCamposUsuario("ODPI_BD.xml", sError) Then
                    Return False
                End If

                'Actualizamos o creamos tabla ORIN
                If Not CreaActualizaTablasCamposUsuario("ORIN_BD.xml", sError) Then
                    Return False
                End If

                'Actualizamos o creamos tabla ORCT
                If Not CreaActualizaTablasCamposUsuario("ORCT_BD.xml", sError) Then
                    Return False
                End If

                'Actualizamos o creamos tabla OITM
                If Not CreaActualizaTablasCamposUsuario("OITM_BD.xml", sError) Then
                    Return False
                End If

                'Actualizamos o creamos tabla OUOM
                If Not CreaActualizaTablasCamposUsuario("OUOM_BD.xml", sError) Then
                    Return False
                End If

                'Actualizamos o creamos tabla OCRD
                If Not CreaActualizaTablasCamposUsuario("OCRD_BD.xml", sError) Then
                    Return False
                End If

                'Actualizamos o creamos tabla OSTC
                If Not CreaActualizaTablasCamposUsuario("OSTC_BD.xml", sError) Then
                    Return False
                End If

                'Actualizamos o creamos tabla BXP_INM_CFDI_CONCPT
                If Not CreaActualizaTablasCamposUsuario("BXP_INM_CFDI_CONCPT_BD.xml", sError) Then
                    Return False
                End If

                'Actualizamos o creamos tabla BXP_INM_CFDI_IMPSTS
                If Not CreaActualizaTablasCamposUsuario("BXP_INM_CFDI_IMPSTS_BD.xml", sError) Then
                    Return False
                End If

                'Actualizamos o creamos tabla BXP_INM_CFDI_TERCRS
                If Not CreaActualizaTablasCamposUsuario("BXP_INM_CFDI_TERCRS_BD.xml", sError) Then
                    Return False
                End If

                'Actualizamos o creamos tabla BXP_INM_CFDI_ADNPRD
                If Not CreaActualizaTablasCamposUsuario("BXP_INM_CFDI_ADNPRD_BD.xml", sError) Then
                    Return False
                End If

                'Actualizamos o creamos tabla BXP_INM_CFDI_PARTE
                If Not CreaActualizaTablasCamposUsuario("BXP_INM_CFDI_PARTE_BD.xml", sError) Then
                    Return False
                End If

                'Actualizamos o creamos tabla BXP_INM_CFDI_PARTEA
                If Not CreaActualizaTablasCamposUsuario("BXP_INM_CFDI_PARTEA_BD.xml", sError) Then
                    Return False
                End If

                'Actualizamos o creamos tabla BXP_IM_CFDI_RELCNDS
                If Not CreaActualizaTablasCamposUsuario("BXP_INM_CFDI_RELCNDS_BD.xml", sError) Then
                    Return False
                End If

                'Actualizamos o creamos tabla BXP_IM_CFDI_ARCHVS
                If Not CreaActualizaTablasCamposUsuario("BXP_INM_CFDI_ARCHVS_BD.xml", sError) Then
                    Return False
                End If

                'Actualizamos o creamos tabla BXP_INM_PAGS_HEADER
                If Not CreaActualizaTablasCamposUsuario("BXP_INM_PAGS_HEADER_BD.xml", sError) Then
                    Return False
                End If

                'Actualizamos o creamos tabla BXP_INM_PAGS_IMPSTS
                If Not CreaActualizaTablasCamposUsuario("BXP_INM_PAGS_IMPSTS_BD.xml", sError) Then
                    Return False
                End If

                'Actualizamos o creamos tabla BXP_INM_PAGS_DOCREL
                If Not CreaActualizaTablasCamposUsuario("BXP_INM_PAGS_DOCREL_BD.xml", sError) Then
                    Return False
                End If

                'Actualizamos o creamos tabla BXP_INM_PAGS_IMDORE
                If Not CreaActualizaTablasCamposUsuario("BXP_INM_PAGS_IMDORE_BD.xml", sError) Then
                    Return False
                End If

                'Actualizamos o creamos tabla BXP_INM_CFDI_HEADER
                If Not CreaActualizaTablasCamposUsuario("BXP_INM_CFDI_HEADER_BD.xml", sError) Then
                    Return False
                End If

                ''Actualizamos o creamos reporte de ingresos/egresos
                If Not CreaRPTs("INV1", "BXP_INM_CFDI40", sError) Then
                    Return False
                End If

                If Not CreaRPTs("INV2", "BXP_INM_CFDI40", sError) Then
                    Return False
                End If

                If Not CreaRPTs("INV3", "BXP_INM_CFDI40", sError) Then
                    Return False
                End If

                If Not CreaRPTs("RIN1", "BXP_INM_CFDI40", sError) Then
                    Return False
                End If

                If Not CreaRPTs("RIN2", "BXP_INM_CFDI40", sError) Then
                    Return False
                End If

                If Not CreaRPTs("DPI1", "BXP_INM_CFDI40", sError) Then
                    Return False
                End If

                If Not CreaRPTs("DPI2", "BXP_INM_CFDI40", sError) Then
                    Return False
                End If

                MostrarMensaje("BXP_CFDI_CAT_ADUANA", FormasMensajes.BarraEstado)

                ''Revisión de catálogos
                If Not Funciones.Genericas.ExisteTablaUsuario(Me, "BXP_CFDI_CAT_ADUANA") Then
                    sboDI.StartTransaction()

                    'Creamos tabla
                    MostrarMensaje("BXP_CFDI_CAT_ADUANA_BD", FormasMensajes.BarraEstado)
                    If Not CreaActualizaTablasCamposUsuario("BXP_CFDI_CAT_ADUANA_BD.xml", sError) Then
                        sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                        Return False
                    End If

                    'Agregamos registros
                    MostrarMensaje("BXP_CFDI_CAT_ADUANA_RG", FormasMensajes.BarraEstado)
                    'If Not AgregaRegistrosUDO("BXP_CFDI_CAT_ADUANA_RG.xml", sError) Then
                    '    sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                    '    Return False
                    'End If

                    sboDI.EndTransaction(BoWfTransOpt.wf_Commit)
                End If

                If Not Funciones.Genericas.ExisteTablaUsuario(Me, "BXP_CFDI_CAT_CLVUND") Then
                    sboDI.StartTransaction()

                    'Creamos tabla
                    If Not CreaActualizaTablasCamposUsuario("BXP_CFDI_CAT_CLVUND_BD.xml", sError) Then
                        sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                        Return False
                    End If

                    'Agregamos registros
                    'If Not AgregaRegistrosUDO("BXP_CFDI_CAT_CLVUND_RG.xml", sError) Then
                    '    sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                    '    Return False
                    'End If

                    sboDI.EndTransaction(BoWfTransOpt.wf_Commit)
                End If

                If Not Funciones.Genericas.ExisteTablaUsuario(Me, "BXP_CFDI_CAT_ESTADO") Then
                    sboDI.StartTransaction()

                    'Creamos tabla
                    If Not CreaActualizaTablasCamposUsuario("BXP_CFDI_CAT_ESTADO_BD.xml", sError) Then
                        sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                        Return False
                    End If

                    'Agregamos registros
                    'If Not AgregaRegistrosUDO("BXP_CFDI_CAT_ESTADO_RG.xml", sError) Then
                    '    sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                    '    Return False
                    'End If

                    sboDI.EndTransaction(BoWfTransOpt.wf_Commit)
                End If

                If Not Funciones.Genericas.ExisteTablaUsuario(Me, "BXP_CFDI_CAT_EXPORT") Then
                    sboDI.StartTransaction()

                    'Creamos tabla
                    If Not CreaActualizaTablasCamposUsuario("BXP_CFDI_CAT_EXPORT_BD.xml", sError) Then
                        sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                        Return False
                    End If

                    'Agregamos registros
                    'If Not AgregaRegistrosUDO("BXP_CFDI_CAT_EXPORT_RG.xml", sError) Then
                    '    sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                    '    Return False
                    'End If

                    sboDI.EndTransaction(BoWfTransOpt.wf_Commit)
                End If

                If Not Funciones.Genericas.ExisteTablaUsuario(Me, "BXP_CFDI_CAT_FORMPG") Then
                    sboDI.StartTransaction()

                    'Creamos tabla
                    If Not CreaActualizaTablasCamposUsuario("BXP_CFDI_CAT_FORMPG_BD.xml", sError) Then
                        sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                        Return False
                    End If

                    'Agregamos registros
                    'If Not AgregaRegistrosUDO("BXP_CFDI_CAT_FORMPG_RG.xml", sError) Then
                    '    sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                    '    Return False
                    'End If

                    sboDI.EndTransaction(BoWfTransOpt.wf_Commit)
                End If

                If Not Funciones.Genericas.ExisteTablaUsuario(Me, "BXP_CFDI_CAT_IMPSTO") Then
                    sboDI.StartTransaction()

                    'Creamos tabla
                    If Not CreaActualizaTablasCamposUsuario("BXP_CFDI_CAT_IMPSTO_BD.xml", sError) Then
                        sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                        Return False
                    End If

                    'Agregamos registros
                    'If Not AgregaRegistrosUDO("BXP_CFDI_CAT_IMPSTO_RG.xml", sError) Then
                    '    sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                    '    Return False
                    'End If

                    sboDI.EndTransaction(BoWfTransOpt.wf_Commit)
                End If

                If Not Funciones.Genericas.ExisteTablaUsuario(Me, "BXP_CFDI_CAT_LOCALD") Then
                    sboDI.StartTransaction()

                    'Creamos tabla
                    If Not CreaActualizaTablasCamposUsuario("BXP_CFDI_CAT_LOCALD_BD.xml", sError) Then
                        sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                        Return False
                    End If

                    'Agregamos registros
                    'If Not AgregaRegistrosUDO("BXP_CFDI_CAT_LOCALD_RG.xml", sError) Then
                    '    sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                    '    Return False
                    'End If

                    sboDI.EndTransaction(BoWfTransOpt.wf_Commit)
                End If

                If Not Funciones.Genericas.ExisteTablaUsuario(Me, "BXP_CFDI_CAT_MESES") Then
                    sboDI.StartTransaction()

                    'Creamos tabla
                    If Not CreaActualizaTablasCamposUsuario("BXP_CFDI_CAT_MESES_BD.xml", sError) Then
                        sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                        Return False
                    End If

                    'Agregamos registros
                    'If Not AgregaRegistrosUDO("BXP_CFDI_CAT_MESES_RG.xml", sError) Then
                    '    sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                    '    Return False
                    'End If

                    sboDI.EndTransaction(BoWfTransOpt.wf_Commit)
                End If

                If Not Funciones.Genericas.ExisteTablaUsuario(Me, "BXP_CFDI_CAT_MONEDA") Then
                    sboDI.StartTransaction()

                    'Creamos tabla
                    If Not CreaActualizaTablasCamposUsuario("BXP_CFDI_CAT_MONEDA_BD.xml", sError) Then
                        sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                        Return False
                    End If

                    'Agregamos registros
                    'If Not AgregaRegistrosUDO("BXP_CFDI_CAT_MONEDA_RG.xml", sError) Then
                    '    sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                    '    Return False
                    'End If

                    sboDI.EndTransaction(BoWfTransOpt.wf_Commit)
                End If

                If Not Funciones.Genericas.ExisteTablaUsuario(Me, "BXP_CFDI_CAT_MTDPGO") Then
                    sboDI.StartTransaction()

                    'Creamos tabla
                    If Not CreaActualizaTablasCamposUsuario("BXP_CFDI_CAT_MTDPGO_BD.xml", sError) Then
                        sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                        Return False
                    End If

                    'Agregamos registros
                    'If Not AgregaRegistrosUDO("BXP_CFDI_CAT_MTDPGO_RG.xml", sError) Then
                    '    sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                    '    Return False
                    'End If

                    sboDI.EndTransaction(BoWfTransOpt.wf_Commit)
                End If

                If Not Funciones.Genericas.ExisteTablaUsuario(Me, "BXP_CFDI_CAT_MUNCPO") Then
                    sboDI.StartTransaction()

                    'Creamos tabla
                    If Not CreaActualizaTablasCamposUsuario("BXP_CFDI_CAT_MUNCPO_BD.xml", sError) Then
                        sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                        Return False
                    End If

                    'Agregamos registros
                    'If Not AgregaRegistrosUDO("BXP_CFDI_CAT_MUNCPO_RG.xml", sError) Then
                    '    sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                    '    Return False
                    'End If

                    sboDI.EndTransaction(BoWfTransOpt.wf_Commit)
                End If

                If Not Funciones.Genericas.ExisteTablaUsuario(Me, "BXP_CFDI_CAT_OBJIMP") Then
                    sboDI.StartTransaction()

                    'Creamos tabla
                    If Not CreaActualizaTablasCamposUsuario("BXP_CFDI_CAT_OBJIMP_BD.xml", sError) Then
                        sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                        Return False
                    End If

                    'Agregamos registros
                    'If Not AgregaRegistrosUDO("BXP_CFDI_CAT_OBJIMP_RG.xml", sError) Then
                    '    sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                    '    Return False
                    'End If

                    sboDI.EndTransaction(BoWfTransOpt.wf_Commit)
                End If

                If Not Funciones.Genericas.ExisteTablaUsuario(Me, "BXP_CFDI_CAT_PAIS") Then
                    sboDI.StartTransaction()

                    'Creamos tabla
                    If Not CreaActualizaTablasCamposUsuario("BXP_CFDI_CAT_PAIS_BD.xml", sError) Then
                        sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                        Return False
                    End If

                    'Agregamos registros
                    'If Not AgregaRegistrosUDO("BXP_CFDI_CAT_PAIS_RG.xml", sError) Then
                    '    sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                    '    Return False
                    'End If

                    sboDI.EndTransaction(BoWfTransOpt.wf_Commit)
                End If

                If Not Funciones.Genericas.ExisteTablaUsuario(Me, "BXP_CFDI_CAT_PERDCD") Then
                    sboDI.StartTransaction()

                    'Creamos tabla
                    If Not CreaActualizaTablasCamposUsuario("BXP_CFDI_CAT_PERDCD_BD.xml", sError) Then
                        sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                        Return False
                    End If

                    'Agregamos registros
                    'If Not AgregaRegistrosUDO("BXP_CFDI_CAT_PERDCD_RG.xml", sError) Then
                    '    sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                    '    Return False
                    'End If

                    sboDI.EndTransaction(BoWfTransOpt.wf_Commit)
                End If

                If Not Funciones.Genericas.ExisteTablaUsuario(Me, "BXP_CFDI_CAT_PTNADN") Then
                    sboDI.StartTransaction()

                    'Creamos tabla
                    If Not CreaActualizaTablasCamposUsuario("BXP_CFDI_CAT_PTNADN_BD.xml", sError) Then
                        sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                        Return False
                    End If

                    'Agregamos registros
                    'If Not AgregaRegistrosUDO("BXP_CFDI_CAT_PTNADN_RG.xml", sError) Then
                    '    sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                    '    Return False
                    'End If

                    sboDI.EndTransaction(BoWfTransOpt.wf_Commit)
                End If

                If Not Funciones.Genericas.ExisteTablaUsuario(Me, "BXP_CFDI_CAT_REGFIS") Then
                    sboDI.StartTransaction()

                    'Creamos tabla
                    If Not CreaActualizaTablasCamposUsuario("BXP_CFDI_CAT_REGFIS_BD.xml", sError) Then
                        sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                        Return False
                    End If

                    'Agregamos registros
                    'If Not AgregaRegistrosUDO("BXP_CFDI_CAT_REGFIS_RG.xml", sError) Then
                    '    sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                    '    Return False
                    'End If

                    sboDI.EndTransaction(BoWfTransOpt.wf_Commit)
                End If

                If Not Funciones.Genericas.ExisteTablaUsuario(Me, "BXP_CFDI_CAT_TIPFAC") Then
                    sboDI.StartTransaction()

                    'Creamos tabla
                    If Not CreaActualizaTablasCamposUsuario("BXP_CFDI_CAT_TIPFAC_BD.xml", sError) Then
                        sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                        Return False
                    End If

                    'Agregamos registros
                    'If Not AgregaRegistrosUDO("BXP_CFDI_CAT_TIPFAC_RG.xml", sError) Then
                    '    sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                    '    Return False
                    'End If

                    sboDI.EndTransaction(BoWfTransOpt.wf_Commit)
                End If

                If Not Funciones.Genericas.ExisteTablaUsuario(Me, "BXP_CFDI_CAT_TIPREL") Then
                    sboDI.StartTransaction()

                    'Creamos tabla
                    If Not CreaActualizaTablasCamposUsuario("BXP_CFDI_CAT_TIPREL_BD.xml", sError) Then
                        sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                        Return False
                    End If

                    'Agregamos registros
                    'If Not AgregaRegistrosUDO("BXP_CFDI_CAT_TIPREL_RG.xml", sError) Then
                    '    sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                    '    Return False
                    'End If

                    sboDI.EndTransaction(BoWfTransOpt.wf_Commit)
                End If

                If Not Funciones.Genericas.ExisteTablaUsuario(Me, "BXP_CFDI_CAT_USCFDI") Then
                    sboDI.StartTransaction()

                    'Creamos tabla
                    If Not CreaActualizaTablasCamposUsuario("BXP_CFDI_CAT_USCFDI_BD.xml", sError) Then
                        sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                        Return False
                    End If

                    'Agregamos registros
                    'If Not AgregaRegistrosUDO("BXP_CFDI_CAT_USCFDI_RG.xml", sError) Then
                    '    sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                    '    Return False
                    'End If

                    sboDI.EndTransaction(BoWfTransOpt.wf_Commit)
                End If

                If Not Funciones.Genericas.ExisteTablaUsuario(Me, "BXP_CFDI_CAT_TASCUO") Then
                    sboDI.StartTransaction()

                    'Creamos tabla
                    If Not CreaActualizaTablasCamposUsuario("BXP_CFDI_CAT_TASCUO_BD.xml", sError) Then
                        sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                        Return False
                    End If

                    'Agregamos registros
                    'If Not AgregaRegistrosUDO("BXP_CFDI_CAT_TASCUO_RG.xml", sError) Then
                    '    sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                    '    Return False
                    'End If

                    sboDI.EndTransaction(BoWfTransOpt.wf_Commit)
                End If

                If Not Funciones.Genericas.ExisteTablaUsuario(Me, "BXP_CFDI_CAT_TIPCOM") Then
                    sboDI.StartTransaction()

                    'Creamos tabla
                    If Not CreaActualizaTablasCamposUsuario("BXP_CFDI_CAT_TIPCOM_BD.xml", sError) Then
                        sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                        Return False
                    End If

                    'Agregamos registros
                    'If Not AgregaRegistrosUDO("BXP_CFDI_CAT_TIPCOM_RG.xml", sError) Then
                    '    sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                    '    Return False
                    'End If

                    sboDI.EndTransaction(BoWfTransOpt.wf_Commit)
                End If

                If Not Funciones.Genericas.ExisteTablaUsuario(Me, "BXP_CFDI_CAT_NPEDAD") Then
                    sboDI.StartTransaction()

                    'Creamos tabla
                    If Not CreaActualizaTablasCamposUsuario("BXP_CFDI_CAT_NPEDAD_BD.xml", sError) Then
                        sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                        Return False
                    End If

                    'Agregamos registros
                    'If Not AgregaRegistrosUDO("BXP_CFDI_CAT_NPEDAD_RG.xml", sError) Then
                    '    sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                    '    Return False
                    'End If

                    sboDI.EndTransaction(BoWfTransOpt.wf_Commit)
                End If

                If Not Funciones.Genericas.ExisteTablaUsuario(Me, "BXP_CFDI_CAT_CLVPOS") Then
                    sboDI.StartTransaction()

                    'Creamos tabla
                    If Not CreaActualizaTablasCamposUsuario("BXP_CFDI_CAT_CLVPOS_BD.xml", sError) Then
                        sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                        Return False
                    End If

                    'Agregamos registros
                    'If Not AgregaRegistrosUDO("BXP_CFDI_CAT_CLVPOS_RG.xml", sError) Then
                    '    sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                    '    Return False
                    'End If

                    sboDI.EndTransaction(BoWfTransOpt.wf_Commit)
                End If

                If Not Funciones.Genericas.ExisteTablaUsuario(Me, "BXP_CFDI_CAT_CODPOS") Then
                    sboDI.StartTransaction()

                    'Creamos tabla
                    If Not CreaActualizaTablasCamposUsuario("BXP_CFDI_CAT_CODPOS_BD.xml", sError) Then
                        sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                        Return False
                    End If

                    'Agregamos registros
                    'If Not AgregaRegistrosUDO("BXP_CFDI_CAT_CODPOS_RG.xml", sError) Then
                    '    sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                    '    Return False
                    'End If

                    sboDI.EndTransaction(BoWfTransOpt.wf_Commit)
                End If

                If Not Funciones.Genericas.ExisteTablaUsuario(Me, "BXP_CFDI_CAT_COLNIA") Then
                    sboDI.StartTransaction()

                    'Creamos tabla
                    If Not CreaActualizaTablasCamposUsuario("BXP_CFDI_CAT_COLNIA_BD.xml", sError) Then
                        sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                        Return False
                    End If

                    'Agregamos registros
                    'If Not AgregaRegistrosUDO("BXP_CFDI_CAT_COLNIA_RG.xml", sError) Then
                    '    sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)

                    '    Return False
                    'End If

                    sboDI.EndTransaction(BoWfTransOpt.wf_Commit)
                End If

                Return True
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                If sboDI.InTransaction Then
                    sboDI.EndTransaction(BoWfTransOpt.wf_RollBack)
                End If

                Return False
            End Try
        End Function

        ''' <summary>
        ''' Función para cargar los filtros de los eventos
        ''' </summary>
        ''' <param name="sError">Variable por referencia donde se guarda el error si es que se genero alguno</param>
        ''' <returns>Regresa true si se cargaron con exito los filtros y false si hubo algún error</returns>
        Private Function CargaFiltros(ByRef sError As String) As Boolean

            Dim sContenido As String
            Dim sboFiltros As EventFilters = Nothing

            Try
                sContenido = Funciones.Genericas.LeerEmbebido(Me, "Filtros.xml")

                sboFiltros = New EventFilters()
                sboFiltros.LoadFromXML(sContenido)

                Return True
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                Return False
            Finally
                Funciones.Genericas.LiberaObjeto(Me, sboFiltros)
            End Try
        End Function

        ''' <summary>
        ''' Función para cargar los menús en la ventana de SAP
        ''' </summary>
        ''' <param name="sError">Variable por referencia donde se guarda el error si es que se genero alguno</param>
        ''' <returns>Regresa true si se cargaron con exito los menús y false si hubo algún error</returns>
        Private Function CargaMenus(ByRef sError As String) As Boolean

            Dim sContenido As String

            Try
                sContenido = Funciones.Genericas.LeerEmbebido(Me, "Menus.xml")

                sboApp.LoadBatchActions(sContenido)

                Return True
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                Return False
            End Try
        End Function

        ''' <summary>
        ''' Función para validar el estado del check box de activar el Add-On y el estado del timbrado automático de la tabla de configuración
        ''' </summary>
        ''' <param name="sError">Variable por referencia donde se guarda el error si es que se genero alguno</param>
        ''' <returns>Regresa true si el proceso fue correcto, false si ocurrió algún error al validar</returns>
        Public Function ValidaValoresDeVentanaConfiguracion(ByRef sError As String) As Boolean

            Dim sQuery As String
            Dim sboConsulta As Recordset

            Try
                'Obtenemos la consulta
                Select Case sboDI.DbServerType
                    Case BoDataServerTypes.dst_HANADB
                        sQuery = Funciones.Genericas.LeerEmbebido(Me, "BXP_Hana_ObtenerAddOnYTimbradoAutoActivo.sql")
                    Case Else
                        sQuery = String.Empty   'Agregar consulta SQL
                End Select

                'Corremos la consulta
                sboConsulta = sboDI.GetBusinessObject(BoObjectTypes.BoRecordset)

                sboConsulta.DoQuery(sQuery)

                'Validamos el resultado
                If sboConsulta.RecordCount = 0 Then
                    Throw New Exception("Error al correr la consulta para validar si el Add-On esta activo, contacte a desarrollo")
                Else
                    If sboConsulta.Fields.Item("ADDON_ACTIVO").Value.ToString.Trim = "Y" Then
                        Variables.Globales.AddOnActivo = True
                    Else
                        Variables.Globales.AddOnActivo = False
                    End If

                    If sboConsulta.Fields.Item("TIMBAUTO_ACTIVO").Value.ToString.Trim = "Y" Then
                        Variables.Globales.TimbradoAutomaticoActivo = True
                    Else
                        Variables.Globales.TimbradoAutomaticoActivo = False
                    End If

                    Variables.Globales.TipoTimbrado = sboConsulta.Fields.Item("TIMBAUTO_ACTIVO").Value.ToString.Trim
                End If

                'Inicializamos la versión del CFDI
                Variables.Globales.VersionCFDI = "4.0"

                Return True
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                Return False
            End Try
        End Function

        ''' <summary>
        ''' Función para agregar uno a uno registros a un UDO
        ''' </summary>
        ''' <param name="sNombreXML">Nombre del archivo que contiene los registros a agregar</param>
        ''' <param name="sError">Variable por referencia donde se guarda el error si es que se genero alguno</param>
        ''' <returns>Regresa false si hubo algún error</returns>
        Private Function AgregaRegistrosUDO(ByVal sNombreXML As String, ByRef sError As String) As Boolean

            Dim sFechaAux As String
            Dim iIndice As Integer
            Dim xmlDoc As XmlDocument
            Dim xmlUDO As XmlNode
            Dim xmlRegistros As XmlNodeList
            Dim xmlCampos As XmlNodeList
            Dim sboServicioCmpn As CompanyService = Nothing
            Dim sboServicioGnrl As GeneralService = Nothing
            Dim sboData As GeneralData = Nothing
            Dim sboParametrosGnrls As GeneralDataParams = Nothing

            Try

                'Recuperamos la información del XML
                xmlDoc = New XmlDocument
                xmlDoc.LoadXml(Funciones.Genericas.LeerEmbebido(Me, sNombreXML))


                'Recuperamos el tag que contiene el UDO
                xmlUDO = xmlDoc.GetElementsByTagName("BOM").Item(0)


                'Recuperamos los registros
                xmlRegistros = xmlDoc.GetElementsByTagName("BO")


                'Obtenemos el company service
                sboServicioCmpn = sboDI.GetCompanyService()


                'Obtenemos el UDO mediante el Code
                sboServicioGnrl = sboServicioCmpn.GetGeneralService(CType(xmlUDO.Attributes, XmlAttributeCollection).ItemOf("UDO").Value.Trim)


                'Inicializamos los registros
                sboData = sboServicioGnrl.GetDataInterface(GeneralServiceDataInterfaces.gsGeneralData)



                iIndice = 0
                For Each xmlRegistro As XmlNode In xmlRegistros
                    'Recuperamos cada campo
                    xmlCampos = xmlRegistro.ChildNodes

                    'Agregamos el campo Code
                    sboData.SetProperty("Code", CStr(iIndice))

                    'Agregamos el resto de campos
                    For Each xmlCampo As XmlNode In xmlCampos
                        If xmlCampo.InnerText.Trim <> String.Empty Then
                            Select Case CType(xmlCampo.Attributes, XmlAttributeCollection).ItemOf("Tipo").Value.Trim
                                Case "Alfa"
                                    MostrarMensaje("xmlCampo.InnerText.Trim Alfa - " + xmlCampo.InnerText.Trim, FormasMensajes.BarraEstado)
                                    sboData.SetProperty(xmlCampo.Name.Trim, xmlCampo.InnerText.Trim)

                                Case "Num"
                                    If xmlCampo.InnerText.Trim = String.Empty Then
                                        sboData.SetProperty(xmlCampo.Name.Trim, 0)
                                    Else
                                        MostrarMensaje("xmlCampo.InnerText.Trim Num - " + xmlCampo.InnerText.Trim, FormasMensajes.BarraEstado)
                                        sboData.SetProperty(xmlCampo.Name.Trim, xmlCampo.InnerText.Trim)
                                    End If
                                Case "Fecha"
                                    'Formato de fecha para campos SAP debe ser yyyy-MM-dd
                                    MostrarMensaje("xmlCampo.InnerText.Trim Fecha - " + xmlCampo.InnerText.Trim, FormasMensajes.BarraEstado)
                                    sFechaAux = String.Format("{0}-{1}-{2}", xmlCampo.InnerText.Trim.Substring(6, 4), xmlCampo.InnerText.Trim.Substring(3, 2), xmlCampo.InnerText.Trim.Substring(0, 2))
                                    sboData.SetProperty(xmlCampo.Name.Trim, sFechaAux)
                            End Select
                        End If
                    Next
                    'Agregamos el registro
                    sboParametrosGnrls = sboServicioGnrl.Add(sboData)

                    MostrarMensaje(String.Format("Se agrego exitosamente el registro {0}", iIndice), FormasMensajes.BarraEstado)

                    iIndice += 1
                Next

                Return True
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                Return False
            Finally
                Funciones.Genericas.LiberaObjeto(Me, sboServicioCmpn)
                Funciones.Genericas.LiberaObjeto(Me, sboServicioGnrl)
                Funciones.Genericas.LiberaObjeto(Me, sboData)
                Funciones.Genericas.LiberaObjeto(Me, sboParametrosGnrls)
            End Try
        End Function

        Private Function CreaRPTs(ByVal sCodigoTipoReporte As String, ByVal sNombreReporte As String, ByRef sError As String) As Boolean

            Dim fileSize As Integer

            Dim sCodigoReporte As String = String.Empty
            Dim sRutaTempRPT As String
            Dim buf() As Byte
            Dim oFile As FileStream
            Dim sboServicioCmpn As CompanyService = Nothing
            Dim sboServicioLayout As ReportLayoutsService = Nothing
            Dim sboReporte As ReportLayout = Nothing
            Dim sboPArametrosReporte As ReportLayoutParams = Nothing
            Dim sboParametrosBlob As BlobParams = Nothing
            Dim sboLlaveSegmento As BlobTableKeySegment = Nothing
            Dim sboBlob As Blob = Nothing

            Try
                'Obtenemos el company service
                sboServicioCmpn = sboDI.GetCompanyService()

                sboServicioLayout = CType(sboDI.GetCompanyService().GetBusinessService(ServiceTypes.ReportLayoutsService), ReportLayoutsService)

                sboReporte = CType(sboServicioLayout.GetDataInterface(ReportLayoutsServiceDataInterfaces.rlsdiReportLayout), ReportLayout)
                sboReporte.Name = sNombreReporte
                sboReporte.TypeCode = sCodigoTipoReporte
                sboReporte.Author = "manager"
                sboReporte.language = sboDI.language
                sboReporte.Category = ReportLayoutCategoryEnum.rlcCrystal

                'Añadir tipo para recuperar el tipo de objeto
                Try
                    sboPArametrosReporte = sboServicioLayout.AddReportLayout(sboReporte)
                Catch ex As Exception
                    sboPArametrosReporte = Nothing
                End Try

                If Not sboPArametrosReporte Is Nothing Then
                    sCodigoReporte = sboPArametrosReporte.LayoutCode
                End If

                'Recupero el CR
                sRutaTempRPT = String.Format("{0}BXP_CFDI_{1}.rpt", Path.GetTempPath, sCodigoTipoReporte)

                Using stm As Stream = Assembly.GetExecutingAssembly().GetManifestResourceStream(Assembly.GetExecutingAssembly.ManifestModule.Name.Replace("dll", "CFDI_40.rpt"))
                    Dim ba(CInt(stm.Length() - 1)) As Byte
                    stm.Read(ba, 0, ba.Length)
                    Dim fs2 As New FileStream(sRutaTempRPT, FileMode.Create, IO.FileAccess.Write)
                    fs2.Write(ba, 0, ba.Length)
                    fs2.Close()
                End Using

                'Especificamos la tabla y campo a actualizar 
                sboParametrosBlob = CType(sboServicioCmpn.GetDataInterface(CompanyServiceDataInterfaces.csdiBlobParams), SAPbobsCOM.BlobParams)
                sboParametrosBlob.Table = "RDOC"
                sboParametrosBlob.Field = "Template"

                'Especificamos el registro del campo blob a asignar
                sboLlaveSegmento = sboParametrosBlob.BlobTableKeySegments.Add()
                sboLlaveSegmento.Name = "DocCode"
                sboLlaveSegmento.Value = sCodigoReporte

                sboBlob = CType(sboServicioCmpn.GetDataInterface(CompanyServiceDataInterfaces.csdiBlob), Blob)

                'Agregamos el rpt al buffer
                oFile = New FileStream(sRutaTempRPT, FileMode.Open)

                fileSize = CType(oFile.Length, Integer)

                ReDim buf(fileSize)

                oFile.Read(buf, 0, fileSize)
                oFile.Close()

                'Comvertimos a base 64 
                sboBlob.Content = Convert.ToBase64String(buf, 0, fileSize)

                Try
                    sboServicioCmpn.SetBlob(sboParametrosBlob, sboBlob)
                Catch ex As Exception
                    Throw New Exception(ex.Message)
                End Try

                Return True
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                Return False
            Finally
                Funciones.Genericas.LiberaObjeto(Me, sboServicioCmpn)
                Funciones.Genericas.LiberaObjeto(Me, sboServicioLayout)
                Funciones.Genericas.LiberaObjeto(Me, sboReporte)
                Funciones.Genericas.LiberaObjeto(Me, sboPArametrosReporte)
                Funciones.Genericas.LiberaObjeto(Me, sboParametrosBlob)
                Funciones.Genericas.LiberaObjeto(Me, sboLlaveSegmento)
                Funciones.Genericas.LiberaObjeto(Me, sboBlob)
            End Try
        End Function
#End Region

#Region "Propiedades"
        ''' <summary>
        ''' Propiedad para acceder al objeto con la conexión UI a SAP Business One
        ''' </summary>
        ''' <returns>Regresa el objeto con la conexión existente a SAP</returns>
        Public ReadOnly Property Sbo_Aplicacion As Application
            Get
                Sbo_Aplicacion = sboApp
            End Get
        End Property

        ''' <summary>
        ''' Propiedad para acceder al objeto con la conexión DI a SAP Business One
        ''' </summary>
        ''' <returns>Regresa el objeto con la conexión existente a SAP</returns>
        Public Property Sbo_DI As SAPbobsCOM.Company
            Get
                Sbo_DI = sboDI
            End Get
            Set(value As SAPbobsCOM.Company)
                sboDI = value
            End Set
        End Property
#End Region
    End Class
End Namespace