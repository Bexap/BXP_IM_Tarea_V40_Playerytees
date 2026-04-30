Imports System.IO
Imports SAPbouiCOM
Imports SAPbobsCOM
Imports System.Threading
Imports System.Reflection
Imports SupportLayer.UI
Imports SupportSAP

Namespace Funciones.Genericas
    ''' <summary>
    ''' Módulo que contiene funciones genéricas como escritura de logs, conversiones o cálculos
    ''' </summary>
    Module Genericas
#Region "Funciones"
        ''' <summary>
        ''' Función para agregar un log de errores o advertencias
        ''' </summary>
        ''' <param name="sTexto">Variable para registrar el texto que se va a agregar al log</param>
        ''' <param name="bConcatenar">Booleano para determinar si se va a  agregar el texto en el documento existente o si se va a reemplazar</param>
        ''' <returns>Regresa true si fue un exito o false si no se logró escribir en el log</returns>
        Public Function AgregaLogSinConexionSAP(ByVal sTexto As String, ByVal bConcatenar As Boolean) As Boolean

            Dim swEscritor As StreamWriter
            Dim sDirectorio As String

            Try
                'Generamos el directorio y nombre del log
                sDirectorio = String.Format("{0}\EventLogs\BXP_{1}{2}{3}_log.txt", DirectorioExe, Date.Now.Year.ToString, Date.Now.Month.ToString, Date.Now.Day.ToString)

                'Abrimos el archivo, si no existe se va a crear
                swEscritor = New StreamWriter(sDirectorio, bConcatenar)

                'Agregamos la línea
                swEscritor.WriteLine(String.Format("{0}: {1}", Date.Now(), sTexto))

                'Guardamos y cerramos el log
                swEscritor.Flush()
                swEscritor.Close()

                Return True
            Catch ex As Exception
                Return False
            End Try
        End Function

        ''' <summary>
        ''' Función para agregar un log de errores o advertencias
        ''' </summary>
        ''' <param name="sTexto">Variable para registrar el texto que se va a agregar al log</param>
        ''' <param name="bConcatenar">Booleano para determinar si se va a  agregar el texto en el documento existente o si se va a reemplazar</param>
        ''' <returns>Regresa true si fue un exito o false si no se logró escribir en el log</returns>
        Public Function AgregaLog(ByVal sTexto As String, ByVal bConcatenar As Boolean) As Boolean

            Dim swEscritor As StreamWriter

            Try
                'Abrimos el archivo, si no existe se va a crear
                swEscritor = New StreamWriter(Variables.Globales.RutaLog, bConcatenar)

                'Agregamos la línea
                swEscritor.WriteLine(String.Format("{0}: {1}", Date.Now(), sTexto))

                'Guardamos y cerramos el log
                swEscritor.Flush()
                swEscritor.Close()

                Return True
            Catch ex As Exception
                Return False
            End Try
        End Function

        ''' <summary>
        ''' Función para validar si la sociedad tiene una licencia activa o no
        ''' </summary>
        ''' <param name="oConexion">Objeto de la clase principal que contiene las conexiones DI y UI de SAP</param>
        ''' <param name="sError">Variable por referencia donde se guarda el error si es que se genero alguno</param>
        ''' <returns>Regresa true si la licencia esta activa y false si no esta activa u ocurrió algún error al validarla</returns>
        Public Function ValidaLicencia(ByRef oConexion As BXP.Principal, ByRef sError As String) As Boolean

            Dim sRespuesta As String
            'Dim lLicenciamiento As New BXP_LicStatus.LIC_STATUS

            Try

                'Variables.Globales.LicenciaActiva = True

                ''Mandamos llamar al servicio web para validación de licencias
                'sRespuesta = lLicenciamiento.ValidaStatus(oConexion.Sbo_Aplicacion.Company.InstallationId.Trim, oConexion.Sbo_Aplicacion.Company.SystemId.Trim, oConexion.Sbo_Aplicacion.Company.DatabaseName.Trim, Variables.Globales.AddOn.Trim)

                sRespuesta = "A"

                ''Validamos la respuesta del servicio web
                If sRespuesta = "A" Then
                    Variables.Globales.LicenciaActiva = True
                    Return True
                Else
                    Variables.Globales.LicenciaActiva = False

                    sError = String.Format("Licencia invalida: {0}", sRespuesta.Trim)

                    Return False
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
        ''' Función para liberar los objetos de tipo COM
        ''' </summary>
        ''' <param name="oConexion">Objeto de la clase principal que contiene las conexiones DI y UI de SAP</param>
        ''' <param name="oObjeto">Objeto a destruir</param>
        ''' <returns></returns>
        Public Function LiberaObjeto(ByRef oConexion As BXP.Principal, ByRef oObjeto As Object) As Boolean

            Dim sError As String = String.Empty

            Try
                If Not IsNothing(oObjeto) Then
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(oObjeto)
                    oObjeto = Nothing
                    GC.Collect()
                End If

                Return True
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                oConexion.MostrarMensaje(sError, BXP.Principal.FormasMensajes.BarraEstado, BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        ''' <summary>
        ''' Función para recuperar el contenido de los archivos incrustados
        ''' </summary>
        ''' <param name="oConexion">Objeto de la clase principal que contiene las conexiones DI y UI de SAP</param>
        ''' <param name="sNombreArchivo">Nombre del archivo a recuperar</param>
        ''' <returns>Regresa una cadena de texto con el contendio del recurso incrustado</returns>
        Public Function LeerEmbebido(ByRef oConexion As BXP.Principal, ByVal sNombreArchivo As String) As String

            Dim sContenido As String
            Dim sRecurso As String
            Dim sError As String = String.Empty

            Try
                sRecurso = Assembly.GetExecutingAssembly.ManifestModule.Name.Replace("dll", sNombreArchivo)

                'Recuperamos el contenido del recurso incrustado
                Using srLector As New StreamReader(Assembly.GetExecutingAssembly().GetManifestResourceStream(sRecurso))
                    sContenido = srLector.ReadToEnd()
                End Using

                Return sContenido
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                oConexion.MostrarMensaje(sError, BXP.Principal.FormasMensajes.CajaTexto, BoStatusBarMessageType.smt_Error)

                Return String.Empty
            End Try
        End Function

        Public Function LeerQuery(ByRef oConexion As BXP.Principal, ByVal sNombreArchivo As String) As SupportLayer.ST.ConsultaSQL

            Dim datos As SupportLayer.UI.Queries

            If IsNothing(oConexion) Then Return Nothing

            datos = New SupportLayer.UI.Queries(SupportLayer.UI.RepositoryType.FileXML, "Consultas\MangerUI.xml")
            If Not datos.LoadQueries(True) Then Throw datos.Exception

            Return datos.GetQuery(oConexion.Sbo_DI.DbServerType.ToString(), sNombreArchivo).Clone()

        End Function

        ''' <summary>
        ''' Función para validar si existe un campo de usuario con el nombre dado
        ''' </summary>
        ''' <param name="oConexion">Objeto de la clase principal que contiene las conexiones DI y UI de SAP</param>
        ''' <param name="sTabla">Nombre de la tabla de usuario a validar</param>
        ''' <returns>Regresa true si la tabla existe en la sociedad</returns>
        Public Function ExisteTablaUsuario(ByRef oConexion As BXP.Principal, ByVal sTabla As String) As Boolean

            Dim sError As String = String.Empty
            Dim userDefined As SupportSAP.UserDefined
            Dim estructura As SupportSAP.ST.Customizations

            Try

                estructura = New SupportSAP.ST.Customizations()
                estructura = estructura.LoadFromFile("BaseDatos", "Archivos")
                'userDefined = New SupportSAP.UserDefined(oConexion.Sbo_DI, estructura, New Monitor())
                userDefined.DeterminaPendientes()

                If estructura.UserTables.Exists(Function(x) Not x.GetExiste()) Then
                    Return False
                End If

                If estructura.UserObjects.Exists(Function(x) Not x.GetExiste()) Then
                    Return False
                End If

                For Each item As SupportSAP.ST.UserTable In estructura.UserTables
                    If item.UserFields.Exists(Function(x) Not x.GetExiste()) Then
                        Return False
                    End If
                Next

                Return True

            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                oConexion.MostrarMensaje(sError, BXP.Principal.FormasMensajes.CajaTexto, BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        ''' <summary>
        ''' Función para validar si existe un campo de usuario con el nombre dado
        ''' </summary>
        ''' <param name="oConexion">Objeto de la clase principal que contiene las conexiones DI y UI a SAP</param>
        ''' <param name="sCampo">Nombre del campo de usuario a validar</param>
        ''' <param name="sTabla">Nombre de la tabla de usuario en la que se va a revisar</param>
        ''' <returns>Regresa true si el campo ya existe en la sociedad</returns>
        Public Function ExisteCampoUsuario(ByRef oConexion As BXP.Principal, ByVal sCampo As String, ByVal sTabla As String) As Boolean

            Dim sError As String = String.Empty
            Dim sQuery As SupportLayer.ST.ConsultaSQL
            Dim sboConsulta As Recordset = Nothing

            Try
                'Recuperamos la consulta
                sQuery = LeerQuery(oConexion, "BXP_ExisteCampoUsuario.sql")

                sQuery.Value = sQuery.Value.Replace("@1", sTabla.Trim)

                If sCampo.StartsWith("U_") Then
                    sQuery.Value = sQuery.Value.Replace("@2", sCampo.Replace("U_", String.Empty).Trim)
                Else
                    sQuery.Value = sQuery.Value.Replace("@2", sCampo.Trim)
                End If

                'Instanciamos y corremos la consulta
                sboConsulta = oConexion.Sbo_DI.GetBusinessObject(BoObjectTypes.BoRecordset)

                sboConsulta.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                'Revisamos y devolvemos el resultado
                If sboConsulta.RecordCount = 0 Then
                    Throw New Exception("Error al correr la consulta de validación de campos de usuario, contactar a desarrollo")
                Else
                    If sboConsulta.Fields.Item("EXISTE").Value = 0 Then
                        Return False
                    Else
                        Return True
                    End If
                End If
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                oConexion.MostrarMensaje(sError, BXP.Principal.FormasMensajes.CajaTexto, BoStatusBarMessageType.smt_Error)

                Return False
            Finally
                LiberaObjeto(oConexion, sboConsulta)
            End Try
        End Function

        ''' <summary>
        ''' Función para validar si existe un UDO con el nombre dado
        ''' </summary>
        ''' <param name="oConexion">Objeto de la clase principal que contiene las conexiones DI y UI a SAP</param>
        ''' <param name="sCodigoUDO">Nombre del UDO a validar</param>
        ''' <returns>Regresa true si el UDO ya existe en la sociedad</returns>
        Public Function ExisteUDO(ByRef oConexion As BXP.Principal, ByVal sCodigoUDO As String) As Boolean
            Dim sError As String = String.Empty
            Dim sQuery As SupportLayer.ST.ConsultaSQL
            Dim sboConsulta As Recordset = Nothing

            Try
                'Recuperamos la consulta
                sQuery = LeerQuery(oConexion, "BXP_ExisteUDO.sql")

                sQuery.Value = sQuery.Value.Replace("@1", sCodigoUDO.Trim)

                'Instanciamos y corremos la consulta
                sboConsulta = oConexion.Sbo_DI.GetBusinessObject(BoObjectTypes.BoRecordset)

                sboConsulta.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                'Revisamos y devolvemos el resultado
                If sboConsulta.RecordCount = 0 Then
                    Throw New Exception("Error al correr la consulta de validación de UDOs, contactar a desarrollo")
                Else
                    If sboConsulta.Fields.Item("EXISTE").Value = 0 Then
                        Return False
                    Else
                        Return True
                    End If
                End If
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                oConexion.MostrarMensaje(sError, BXP.Principal.FormasMensajes.CajaTexto, BoStatusBarMessageType.smt_Error)

                Return False
            Finally
                LiberaObjeto(oConexion, sboConsulta)
            End Try
        End Function

        ''' <summary>
        ''' Función para devolver el directorio registrado en las rutas de vía de acceso de SAP BO de el acceso especificado
        ''' </summary>
        ''' <param name="oConexion">Objeto de la clase principal que contiene las conexiones DI y UI a SAP</param>
        ''' <param name="eViaAcceso">Enum para especificar el directorio de acceso que se desea recuperar</param>
        ''' <param name="sError">Variable por referencia donde se guarda el error si es que se genero alguno</param>
        ''' <returns>String "E" si hubo algún error, devuelve cadena vacía si no se tiene configurada la ruta, devuelve la cadena encontrada en la configuración de SAP BO</returns>
        Public Function ObtenerDirectorioAccesoSAP(ByRef oConexion As BXP.Principal, ByVal eViaAcceso As Variables.Globales.ViasAcceso, ByRef sError As String) As String

            Dim sDirectorioSAP As String
            Dim sQuery As SupportLayer.ST.ConsultaSQL
            Dim sboConsulta As Recordset = Nothing

            Try
                'Recuperamos la consulta
                sQuery = LeerQuery(oConexion, "BXP_ObtenerViasAccesoSAP.sql")

                'Corremos la consulta
                sboConsulta = oConexion.Sbo_DI.GetBusinessObject(BoObjectTypes.BoRecordset)

                sboConsulta.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                'Validamos el resultado
                If sboConsulta.RecordCount = 0 Then
                    Throw New Exception("Error al consultar la vía de acceso, contacte a desarrollo")
                Else
                    Select Case eViaAcceso
                        Case Variables.Globales.ViasAcceso.Word
                            If sboConsulta.Fields.Item("WORD").Value.ToString.Trim <> String.Empty Then
                                sDirectorioSAP = sboConsulta.Fields.Item("WORD").Value.ToString.Trim
                            Else
                                sDirectorioSAP = String.Empty
                            End If
                        Case Variables.Globales.ViasAcceso.Excel
                            If sboConsulta.Fields.Item("EXCEL").Value.ToString.Trim <> String.Empty Then
                                sDirectorioSAP = sboConsulta.Fields.Item("EXCEL").Value.ToString.Trim
                            Else
                                sDirectorioSAP = String.Empty
                            End If
                        Case Variables.Globales.ViasAcceso.Imagenes
                            If sboConsulta.Fields.Item("IMAGENES").Value.ToString.Trim <> String.Empty Then
                                sDirectorioSAP = sboConsulta.Fields.Item("IMAGENES").Value.ToString.Trim
                            Else
                                sDirectorioSAP = String.Empty
                            End If
                        Case Variables.Globales.ViasAcceso.Anexos
                            If sboConsulta.Fields.Item("ANEXOS").Value.ToString.Trim <> String.Empty Then
                                sDirectorioSAP = sboConsulta.Fields.Item("ANEXOS").Value.ToString.Trim
                            Else
                                sDirectorioSAP = String.Empty
                            End If
                        Case Variables.Globales.ViasAcceso.Ampliaciones
                            If sboConsulta.Fields.Item("AMPLIACIONES").Value.ToString.Trim <> String.Empty Then
                                sDirectorioSAP = sboConsulta.Fields.Item("AMPLIACIONES").Value.ToString.Trim
                            Else
                                sDirectorioSAP = String.Empty
                            End If
                        Case Variables.Globales.ViasAcceso.XML
                            If sboConsulta.Fields.Item("XML").Value.ToString.Trim <> String.Empty Then
                                sDirectorioSAP = sboConsulta.Fields.Item("XML").Value.ToString.Trim
                            Else
                                sDirectorioSAP = String.Empty
                            End If
                        Case Else
                            Throw New Exception(String.Format("La vía de acceso solicitada no esta configurada ({0}), contacte a desarrollo", eViaAcceso.ToString))
                    End Select
                End If

                Return sDirectorioSAP
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                Return "E"
            Finally
                LiberaObjeto(oConexion, sboConsulta)
            End Try
        End Function

        <STAThread>
        Private Sub EjecutarExploradorArchivos()

            'Dim oExplorador As New System.Windows.Forms.OpenFileDialog

            'Try
            '    'Inicializamos valores de explorador
            '    oExplorador.Title = "Seleccionar archivo"
            '    oExplorador.Filter = "Todos los archivos|*.*"

            '    If oExplorador.ShowDialog() = Windows.Forms.DialogResult.OK Then
            '        Variables.Globales.RespuestaExploradorArchivos = oExplorador.FileName
            '    Else
            '        Variables.Globales.RespuestaExploradorArchivos = String.Empty
            '    End If
            'Catch ex As Exception
            '    Variables.Globales.RespuestaExploradorArchivos = String.Empty
            'End Try
        End Sub

        Public Function AbrirExploradorArchivos() As String

            Dim sError As String = String.Empty
            Dim sRespuesta As String = String.Empty

            Dim trdHilo As Thread

            Try
                'Limpiamos la variable de respuesta
                Variables.Globales.RespuestaExploradorArchivos = String.Empty

                'Creamos el nuevo hilo
                trdHilo = New Thread(New ThreadStart(AddressOf EjecutarExploradorArchivos))
                trdHilo.SetApartmentState(ApartmentState.STA)
                trdHilo.Start()

                While trdHilo.IsAlive
                    Thread.Sleep(1000)
                End While

                If Variables.Globales.RespuestaExploradorArchivos <> String.Empty Then
                    Return Variables.Globales.RespuestaExploradorArchivos
                Else
                    Throw New Exception("No se recibió la ruta del archivo")
                End If
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("E - {0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("E - {0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                Return sError
            End Try
        End Function

        Public Function ColocaDecimales_StrToStr(ByVal iDecimales As Integer, ByVal sValor As String, ByRef sError As String) As String

            Dim dValor As Double
            Dim sResultado As String
            Dim sFormato As String

            Try
                'Validamos que no tenga comas
                sResultado = sValor.Trim.Replace(",", String.Empty)

                'Obtenemos el double
                If Not Double.TryParse(sResultado, dValor) Then
                    Throw New Exception("No se logró manipular el número de decimales, contacte a desarrollo")
                End If

                'Redondeamos
                dValor = Math.Round(dValor, iDecimales, MidpointRounding.AwayFromZero)

                'Generamos el formato
                sFormato = String.Format("#0.{0}", New String("0"c, iDecimales))

                'Damos formato final
                sResultado = dValor.ToString(sFormato)

                Select Case sResultado
                    Case "1.00"
                        sResultado = "1"
                    Case "0.00"
                        sResultado = "0"
                End Select

                Return sResultado
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("E - {0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("E - {0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                Throw New Exception(sError)
            End Try
        End Function
#End Region

#Region "Propiedades"
        ''' <summary>
        ''' Función de solo lectura para obtener el directorio raíz
        ''' </summary>
        ''' <returns>Devuelve un string con el directorio raíz del ejecutable</returns>
        Public ReadOnly Property DirectorioExe() As String
            Get
                Return Replace(Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().GetName().CodeBase), "file:\", "").ToString.Trim
            End Get
        End Property
#End Region
    End Module
End Namespace