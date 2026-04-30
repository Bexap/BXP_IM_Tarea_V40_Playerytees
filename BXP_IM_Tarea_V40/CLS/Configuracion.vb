Imports System.IO
Imports SAPbouiCOM
Imports System.Reflection

Namespace BXP
    Public Class Configuracion
#Region "Atributos"

#End Region

#Region "Constructor"

#End Region

#Region "Eventos"
        ''' <summary>
        ''' función para manejar el evento del menú para la ventana de configuración
        ''' </summary>
        ''' <param name="oConexion">Objeto de la clase principal que contiene las conexiones DI y UI de SAP</param>
        ''' <param name="pVal">Variable de tipo referencia que contiene la información del momento del evento y el ID del menú que lo activo</param>
        ''' <param name="BubbleEvent">Variable de tipo referencia para permitir o evitar que SAP procese el evento activado</param>
        ''' <returns>Regresa true si el evento se llevo acabo de forma exitosa, false si hubo algún error</returns>
        Public Function SBO_MenuEvent(ByRef oConexion As BXP.Principal, ByRef pVal As MenuEvent, ByRef BubbleEvent As Boolean) As Boolean

            Dim sError As String = String.Empty

            Try
                'Cargamos la ventana
                If Not CargaVentana(oConexion, sError) Then
                    oConexion.MostrarMensaje(sError, BXP.Principal.FormasMensajes.BarraEstado, BoStatusBarMessageType.smt_Error)

                    Return False
                End If

                Return True
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                oConexion.MostrarMensaje(sError, BXP.Principal.FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        ''' <summary>
        ''' Función para manejar los eventos de los controles de la ventana de configuración
        ''' </summary>
        ''' <param name="oConexion">Objeto de la clase principal que contiene las conexiones DI y UI de SAP</param>
        ''' <param name="FormUID">Variable que contiene el ID único del form que activo el evento</param>
        ''' <param name="pVal">Variable de tipo referencia que contiene la información del momento y tipo del evento activado, así como el ID del controlador que lo activo</param>
        ''' <param name="BubbleEvent">Variable de tipo referencia para permitir o evitar que SAP procese el evento activado</param>
        ''' <returns>True si el evento se proceso correctamente, false si hubo algún error</returns>
        Public Function ItemEvent(ByRef oConexion As BXP.Principal, ByVal FormUID As String, ByRef pVal As ItemEvent, ByRef BubbleEvent As Boolean) As Boolean

            Dim sError As String = String.Empty

            Try
                If pVal.BeforeAction Then
                    Select Case pVal.EventType
                        Case BoEventTypes.et_ITEM_PRESSED
                            Select Case pVal.ItemUID
                                Case "1"
                                    If Not ActualizaEstadosGlobales(oConexion, FormUID, sError) Then
                                        oConexion.MostrarMensaje(sError, BXP.Principal.FormasMensajes.BarraEstado, BoStatusBarMessageType.smt_Error)

                                        Return False
                                    End If
                                Case Else
                                    'No hace nada
                            End Select
                        Case Else
                            'No hace nada
                    End Select
                Else
                    Select Case pVal.EventType
                        Case BoEventTypes.et_ITEM_PRESSED
                            Select Case pVal.ItemUID
                                Case "btCPFX"
                                    If Not CargaCertificados(oConexion, FormUID, sError) Then
                                        oConexion.MostrarMensaje(sError, BXP.Principal.FormasMensajes.BarraEstado, BoStatusBarMessageType.smt_Error)

                                        Return False
                                    End If
                                Case "btActBD"
                                    If Not ActualizaBaseDatos(oConexion, FormUID, sError) Then
                                        oConexion.MostrarMensaje(sError, BXP.Principal.FormasMensajes.BarraEstado, BoStatusBarMessageType.smt_Error)

                                        Return False
                                    End If
                                Case Else
                                    'No hace nada
                            End Select
                        Case BoEventTypes.et_COMBO_SELECT
                            Select Case pVal.ItemUID
                                Case "cbFAccCer"
                                    If Not ControlaCamposCertificados(oConexion, FormUID, sError) Then
                                        oConexion.MostrarMensaje(sError, BXP.Principal.FormasMensajes.BarraEstado, BoStatusBarMessageType.smt_Error)

                                        Return False
                                    End If
                                Case Else
                                    'No hace nada
                            End Select
                        Case Else
                            'No hace nada
                    End Select
                End If

                Return True
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                oConexion.MostrarMensaje(sError, BXP.Principal.FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function
#End Region

#Region "Metodos"
        ''' <summary>
        ''' Función para cargar la ventana de configuración desde el XML
        ''' </summary>
        ''' <param name="oConexion">Objeto de la clase principal que contiene las conexiones DI y UI de SAP</param>
        ''' <param name="sError">Variable por referencia donde se guarda el error si es que se genero alguno</param>
        ''' <returns>True si la carga de la ventana fue exitosa, false si ocurrió algún error</returns>
        Private Function CargaVentana(ByRef oConexion As BXP.Principal, ByRef sError As String) As Boolean

            Dim sboParametros As FormCreationParams = Nothing
            Dim sboForma As Form = Nothing

            Try
                'Inicializamos los parametros con el XML
                sboParametros = oConexion.Sbo_Aplicacion.CreateObject(BoCreatableObjectType.cot_FormCreationParams)

                sboParametros.XmlData = Funciones.Genericas.LeerEmbebido(oConexion, "BXP_INM_CONFIG_FM.xml")

                sboForma = oConexion.Sbo_Aplicacion.Forms.AddEx(sboParametros)

                'Cargamos los datos de la configuración
                If Not CargaDatos(oConexion, sboForma, sError) Then
                    sboForma.Items.Item("2").Click(BoCellClickType.ct_Regular)

                    Return False
                End If

                sboForma.Visible = True

                oConexion.MostrarMensaje("Ventana de configuración cargada con exito", Principal.FormasMensajes.BarraEstado, BoStatusBarMessageType.smt_Success)

                Return True
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                Return False
            Finally
                Funciones.Genericas.LiberaObjeto(oConexion, sboParametros)
                Funciones.Genericas.LiberaObjeto(oConexion, sboForma)
            End Try
        End Function

        ''' <summary>
        ''' Función para cargar los datos de la configuración
        ''' </summary>
        ''' <param name="oConexion">Objeto de la clase principal que contiene las conexiones DI y UI de SAP</param>
        ''' <param name="sboForma">Objeto para acceder a los controles del form</param>
        ''' <param name="sError">Variable por referencia donde se guarda el error si es que se genero alguno</param>
        ''' <returns>True si la información se cargo con éxito, false si hubo algún error</returns>
        Private Function CargaDatos(ByRef oConexion As BXP.Principal, ByRef sboForma As Form, ByRef sError As String) As Boolean

            Dim sboCondiciones As Conditions = Nothing
            Dim sboCondicion As Condition = Nothing

            Try
                sboForma.Mode = BoFormMode.fm_OK_MODE

                'Recuperamos el registro de configuración
                sboCondiciones = New Conditions

                sboCondicion = sboCondiciones.Add()

                sboCondicion.Alias = "Code"
                sboCondicion.Operation = BoConditionOperation.co_EQUAL
                sboCondicion.CondVal = "CON"

                With sboForma.DataSources.DBDataSources.Item("@BXP_INM_CONFIG")
                    .Query(sboCondiciones)
                    .Offset = 0
                End With

                'Inicializamos estado de controles para acceso a certificados
                If Not ControlaCamposCertificados(oConexion, sboForma.UniqueID, sError) Then
                    Return False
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
                Funciones.Genericas.LiberaObjeto(oConexion, sboCondiciones)
                Funciones.Genericas.LiberaObjeto(oConexion, sboCondicion)
            End Try
        End Function

        ''' <summary>
        ''' Función para controlar el estado editable o no de los campos para cargar los certificados dependiendo del combo de forma de acceso a certificados
        ''' </summary>
        ''' <param name="oConexion">Objeto de la clase principal que contiene las conexiones DI y UI de SAP</param>
        ''' <param name="sFormaUID">Variable que contiene el ID único del form que activo el evento</param>
        ''' <param name="sError">Variable por referencia donde se guarda el error si es que se genero alguno</param>
        ''' <returns>False si ocurrió algún error</returns>
        Private Function ControlaCamposCertificados(ByRef oConexion As BXP.Principal, ByRef sFormaUID As String, ByRef sError As String) As Boolean

            Dim sboForma As Form = Nothing

            Try
                'Recuperamos el control de la forma
                sboForma = oConexion.Sbo_Aplicacion.Forms.Item(sFormaUID)

                Select Case CType(sboForma.Items.Item("cbFAccCer").Specific, ComboBox).Selected.Value.Trim
                    Case "RC"
                        CType(sboForma.Items.Item("etCPfx").Specific, EditText).Item.Enabled = True
                    Case "WB_SBO"
                        CType(sboForma.Items.Item("etCPfx").Specific, EditText).Item.Enabled = False
                    Case "EA"
                        CType(sboForma.Items.Item("etCPfx").Specific, EditText).Item.Enabled = False
                    Case Else
                        CType(sboForma.Items.Item("etCPfx").Specific, EditText).Item.Enabled = False
                End Select

                Return True
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                Return False
            Finally
                Funciones.Genericas.LiberaObjeto(oConexion, sboForma)
            End Try
        End Function

        ''' <summary>
        ''' Función para gestionar los controles para la carga de certificados dependiendo de la forma seleccionada en el combo box
        ''' </summary>
        ''' <param name="oConexion">Objeto de la clase principal que contiene las conexiones DI y UI de SAP</param>
        ''' <param name="sFormaUID">Variable que contiene el ID único del form que activo el evento</param>
        ''' <param name="sError">Variable por referencia donde se guarda el error si es que se genero alguno</param>
        ''' <returns>True si el proceso de carga se realizó correctamente</returns>
        Private Function CargaCertificados(ByRef oConexion As BXP.Principal, ByVal sFormaUID As String, ByRef sError As String) As Boolean

            Dim sboForma As Form = Nothing
            Dim sDirectorioAccesoSAP As String
            Dim sDirectorioCert As String
            Dim sDirectorioArchivo As String
            Dim sNombreArchivo As String

            Try
                'Obtenemos el directorio donde se va a guardar
                sDirectorioAccesoSAP = Funciones.Genericas.ObtenerDirectorioAccesoSAP(oConexion, Variables.Globales.ViasAcceso.Anexos, sError)

                If sDirectorioAccesoSAP = "E" Then
                    Throw New Exception(sError)
                End If

                If sDirectorioAccesoSAP = String.Empty Then
                    sError = "Primero debe configurar la vía de acceso para los archivos de anexos"

                    Return False
                End If

                If sDirectorioAccesoSAP.EndsWith("\") Then
                    sDirectorioCert = String.Format("{0}Conf_{1}", sDirectorioAccesoSAP, oConexion.Sbo_Aplicacion.Company.DatabaseName.Trim)
                Else
                    sDirectorioCert = String.Format("{0}\Conf_{1}", sDirectorioAccesoSAP, oConexion.Sbo_Aplicacion.Company.DatabaseName.Trim)
                End If

                'Validamos que exista el directorio, si no existe, lo creamos
                If Not Directory.Exists(sDirectorioCert) Then
                    Directory.CreateDirectory(sDirectorioCert)
                End If

                'Recuperamos el control de la forma
                sboForma = oConexion.Sbo_Aplicacion.Forms.Item(sFormaUID)

                'El combo box nos dirá de que forma tratar el archivo
                Select Case CType(sboForma.Items.Item("cbFAccCer").Specific, ComboBox).Selected.Value.Trim
                    Case "RC"   'Ruta compartida
                        'Validamos que se haya ingresado una ruta
                        If CType(sboForma.Items.Item("etCPfx").Specific, EditText).Value.Trim = String.Empty Then
                            sError = "Primero debe ingresar la ruta y nombre del archivo donde se localiza el certificado .pfx"

                            Return False
                        End If

                        'Validamos si existe el archivo
                        If Not File.Exists(CType(sboForma.Items.Item("etCPfx").Specific, EditText).Value.Trim) Then
                            sError = "La ruta o archivo especificados para el .pfx no existe o es inalcanzable, asegurese de que haya ingresado una ruta y archivo válidos"

                            Return False
                        End If

                        'Validamos que la extensión del archivo sea correcta
                        If Path.GetExtension(CType(sboForma.Items.Item("etCPfx").Specific, EditText).Value.Trim) <> ".pfx" Then
                            sError = "El archivo no es del tipo certificado (.pfx), asegurese de que haya ingresado un archivo válido"

                            Return False
                        End If

                        'Copiamos el certificado a la ruta de configuración
                        sNombreArchivo = CType(sboForma.Items.Item("etCPfx").Specific, EditText).Value.Trim.Substring(CType(sboForma.Items.Item("etCPfx").Specific, EditText).Value.Trim.LastIndexOf("\"))
                        sDirectorioCert = String.Format("{0}{1}", sDirectorioCert, sNombreArchivo)

                        File.Copy(CType(sboForma.Items.Item("etCPfx").Specific, EditText).Value.Trim, sDirectorioCert, True)

                        'Actualizamos el campo
                        CType(sboForma.Items.Item("etCPfx").Specific, EditText).Value = sDirectorioCert
                    Case "WB_SBO"   'Mediante web browser nativo de SAP BO
                        'Validamos que env erdad sea web browser
                        If Not oConexion.Sbo_Aplicacion.ClientType = BoClientType.ct_Browser Then
                            sError = "SAP BO no se esta corriendo desde el web browser nativo de SAP, elija otra opción para subir el archivo"

                            Return False
                        End If

                        'Solicitamos el archivo
                        sDirectorioArchivo = oConexion.Sbo_Aplicacion.GetFileFromBrowser()

                        'Validamos que se haya ingresado una ruta
                        If sDirectorioArchivo = String.Empty Then
                            sError = "No se seleccionó ningún archivo del certificado .pfx"

                            Return False
                        End If

                        'Validamos si existe el archivo
                        If Not File.Exists(sDirectorioArchivo) Then
                            sError = "La ruta o archivo especificados para el .pfx no existe o es inalcanzable, contacte a desarrollo"

                            Return False
                        End If

                        'Validamos que la extensión del archivo sea correcta
                        If Path.GetExtension(sDirectorioArchivo) <> ".pfx" Then
                            sError = "El archivo no es del tipo certificado (.pfx), asegurese de que haya ingresado un archivo válido"

                            Return False
                        End If

                        'Copiamos el certificado a la ruta de configuración
                        sNombreArchivo = sDirectorioArchivo.Substring(sDirectorioArchivo.LastIndexOf("\"))
                        sDirectorioCert = String.Format("{0}{1}", sDirectorioCert, sNombreArchivo)

                        File.Copy(sDirectorioArchivo, sDirectorioCert, True)

                        'Actualizamos el campo
                        CType(sboForma.Items.Item("etCPfx").Specific, EditText).Value = sDirectorioCert
                    Case "EA"   'Desde el explorador de archivos local
                        'Validamos que env erdad sea web browser
                        If Not oConexion.Sbo_Aplicacion.ClientType = BoClientType.ct_Desktop Then
                            sError = "SAP BO no se esta corriendo on premise (desde escritorio), elija otra opción para subir el archivo"

                            Return False
                        End If

                        'Solicitamos el archivo
                        sDirectorioArchivo = Funciones.Genericas.AbrirExploradorArchivos()

                        'Validamos que se haya ingresado una ruta
                        If sDirectorioArchivo = String.Empty Then
                            sError = "No se seleccionó ningún archivo del certificado .pfx"

                            Return False
                        End If

                        'Validamos si existe el archivo
                        If Not File.Exists(sDirectorioArchivo) Then
                            sError = "La ruta o archivo especificados para el .pfx no existe o es inalcanzable, contacte a desarrollo"

                            Return False
                        End If

                        'Validamos que la extensión del archivo sea correcta
                        If Path.GetExtension(sDirectorioArchivo) <> ".pfx" Then
                            sError = "El archivo no es del tipo certificado (.pfx), asegurese de que haya ingresado un archivo válido"

                            Return False
                        End If

                        'Copiamos el certificado a la ruta de configuración
                        sNombreArchivo = sDirectorioArchivo.Substring(sDirectorioArchivo.LastIndexOf("\"))
                        sDirectorioCert = String.Format("{0}{1}", sDirectorioCert, sNombreArchivo)

                        File.Copy(sDirectorioArchivo, sDirectorioCert, True)

                        'Actualizamos el campo
                        CType(sboForma.Items.Item("etCPfx").Specific, EditText).Value = sDirectorioCert
                    Case Else
                        oConexion.MostrarMensaje("Primero selecione el método de acceso para cargar los certificados desde el combo box", Principal.FormasMensajes.CajaTexto)

                        Return True
                End Select

                Return True
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                Return False
            Finally
                Funciones.Genericas.LiberaObjeto(oConexion, sboForma)
            End Try
        End Function

        ''' <summary>
        ''' Función para mandar actualizar la base de datos en caso de ser necesario
        ''' </summary>
        ''' <param name="oConexion">Objeto de la clase principal que contiene las conexiones DI y UI de SAP</param>
        ''' <param name="sFormaUID">Variable que contiene el ID único del form que activo el evento</param>
        ''' <param name="sError">Variable por referencia donde se guarda el error si es que se genero alguno</param>
        ''' <returns>Regresa false si hubo algún error</returns>
        Private Function ActualizaBaseDatos(ByRef oConexion As BXP.Principal, ByVal sFormaUID As String, ByRef sError As String) As Boolean

            Dim sboForma As Form = Nothing

            Try
                'Recuperamos el control de la forma
                sboForma = oConexion.Sbo_Aplicacion.Forms.Item(sFormaUID)

                sboForma.Items.Item("btActBD").Enabled = False

                oConexion.MostrarMensaje("Validando estructura de base de datos", Principal.FormasMensajes.BarraEstado)

                If Not oConexion.EjecutaActualizacionBD(sError) Then
                    Return False
                End If

                oConexion.MostrarMensaje("Estructura de base de datos actualizada", Principal.FormasMensajes.BarraEstado)

                Return True
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                Return False
            Finally
                Try
                    sboForma.Items.Item("btActBD").Enabled = True
                Catch ex As Exception
                    'Si el usuario dió a aceptar al mensaje de que se deben cerrar las ventanas debido a que se agregaron campos de usuario la ventana no estará abierta,
                    'se tiene este try/catch para evitar que se muestre el error
                End Try

                Funciones.Genericas.LiberaObjeto(oConexion, sboForma)
            End Try
        End Function

        ''' <summary>
        ''' Función para mantener actualizado el estado activo o inactivo del Add-On y si el timbrado automático esta habilitado cuando se manda actualizar la configuración
        ''' </summary>
        ''' <param name="oConexion">Objeto de la clase principal que contiene las conexiones DI y UI de SAP</param>
        ''' <param name="sFormaUID">Variable que contiene el ID único del form que activo el evento</param>
        ''' <param name="sError">Variable por referencia donde se guarda el error si es que se genero alguno</param>
        ''' <returns>Regresa false si ocurrió un error</returns>
        Private Function ActualizaEstadosGlobales(ByRef oConexion As BXP.Principal, ByVal sFormaUID As String, ByRef sError As String) As Boolean

            Dim sboForma As Form = Nothing

            Try
                'Recuperamos el control de la forma
                sboForma = oConexion.Sbo_Aplicacion.Forms.Item(sFormaUID)

                If sboForma.Mode <> BoFormMode.fm_UPDATE_MODE Then
                    Return True
                End If

                'Estamos en Modo actualizar, actualizamos el estado del Add-On
                If CType(sboForma.Items.Item("ckActAddOn").Specific, CheckBox).Checked Then
                    Variables.Globales.AddOnActivo = True
                Else
                    Variables.Globales.AddOnActivo = False
                End If

                'Actualizamos el estado de el timbrado automático
                If CType(sboForma.Items.Item("ckTimbAuto").Specific, CheckBox).Checked Then
                    Variables.Globales.TimbradoAutomaticoActivo = True
                Else
                    Variables.Globales.TimbradoAutomaticoActivo = False
                End If

                Select Case CType(sboForma.Items.Item("cbTipoTimb").Specific, ComboBox).Selected.Value
                    Case "C"
                        Variables.Globales.TipoTimbrado = "C"
                    Case "S"
                        Variables.Globales.TipoTimbrado = "S"
                    Case Else
                        Variables.Globales.TipoTimbrado = "C"
                End Select

                Return True
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                Return False
            Finally
                Funciones.Genericas.LiberaObjeto(oConexion, sboForma)
            End Try
        End Function
#End Region

#Region "Prpiedades"

#End Region
    End Class
End Namespace