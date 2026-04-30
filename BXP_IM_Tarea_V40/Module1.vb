Imports System.IO
Imports SAPbobsCOM
Imports System.Xml
Imports System.Timers
Imports System.Reflection


Namespace BXP



    Module Module1



        Public vLog = New Log

        Sub Main()
            Try
                'If Not EventLog.SourceExists("ServicioTimbrado") Then
                '    EventLog.CreateEventSource("ServicioTimbrado", "Log_ServicioTimbrado")
                'End If

                'EventLog.Source = "ServicioTimbrado"

                vLog.EscribirErrores("Log_ServicioTimbrado")
                OnTimer()
            Catch ex As Exception

            End Try

        End Sub

        Private Sub OnTimer()

            Dim sError As String = String.Empty
            Dim lListaSociedades As New List(Of DatosSociedad)
            Dim lListaDocumentos As New List(Of DatosDocumento)
            Dim sboConexionSociedad As SAPbobsCOM.Company = Nothing

            Try



                'Leemos las configuraciones
                If Not LeerConfiguraciones(lListaSociedades, sError) Then

                    vLog.EscribirErrores("OnTimer " + sError)
                    Exit Try
                End If

                'Ciclo por sociedad
                For Each oSociedad As DatosSociedad In lListaSociedades
                    'Ejecutar inicio de DI API
                    If Not ConectarSociedad(sboConexionSociedad, oSociedad, sError) Then
                        vLog.EscribirErrores("OnTimer 1 " + sError)
                        Continue For
                    End If

                    'If Not LlevaRegistroCFDINC(sboConexionSociedad, "A", sError) Then
                    '    'oConexion.MostrarMensaje(sError, BXP.Principal.FormasMensajes.BarraEstado, BoStatusBarMessageType.smt_Error)

                    '    vLog.EscribirErrores("OnTimer " + sError)
                    '    Exit Try
                    'End If


                    'If Not LlevaRegistroCFDIFC(sboConexionSociedad, "A", sError) Then
                    '    'oConexion.MostrarMensaje(sError, BXP.Principal.FormasMensajes.BarraEstado, BoStatusBarMessageType.smt_Error)

                    '    vLog.EscribirErrores("OnTimer " + sError)
                    '    Exit Try
                    'End If


                    'Ejecutar consulta para obtener documentos a timbrar
                    If Not RecuperarDocumentosATimbrar(sboConexionSociedad, lListaDocumentos, sError) Then
                        vLog.EscribirErrores("OnTimer 2 " + sError)
                        Continue For
                    End If

                    vLog.EscribirErrores(String.Format("({0}) Se van a procesar {1} documentos ", oSociedad.BaseDatos, lListaDocumentos.Count.ToString))

                    If lListaDocumentos.Count > 0 Then
                        'EventLog.WriteEntry(String.Format("({0}) Se van a procesar {1} documentos ", oSociedad.BaseDatos, lListaDocumentos.Count.ToString), EventLogEntryType.Information, eventId)
                        vLog.EscribirErrores(String.Format("({0}) Se van a procesar {1} documentos ", oSociedad.BaseDatos, lListaDocumentos.Count.ToString))
                    End If

                    'Ciclo de timbrado
                    For Each oDocumento As DatosDocumento In lListaDocumentos
                        'EventLog.WriteEntry(String.Format("({0}) Inicia proceso para CFDI {1}", oSociedad.BaseDatos, oDocumento.DocEntryCFDI), EventLogEntryType.Information, eventId)
                        vLog.EscribirErrores(String.Format("({0}) Inicia proceso para CFDI {1}", oSociedad.BaseDatos, oDocumento.DocEntryCFDI))



                        If Not MandarTimbrarDocumento(sboConexionSociedad, oDocumento, sError) Then
                            'EventLog.WriteEntry(sError, EventLogEntryType.Error, eventId)
                            vLog.EscribirErrores(sError)
                            Continue For
                        End If
                    Next

                Next

            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                vLog.EscribirErrores("OnTimer 5 Error " + sError)
            Finally
                LiberaObjeto(sboConexionSociedad)
            End Try
        End Sub


        Public Function LiberaObjeto(ByRef oObjeto As Object) As Boolean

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

                vLog.EscribirErrores("LiberaObjeto 5 Error " + sError)

                Return False
            End Try
        End Function

        Public Function LeerEmbebido(ByVal sNombreArchivo As String) As String

            Dim sContenido As String
            Dim sRecurso As String
            Dim sError As String = String.Empty

            Try
                sRecurso = Assembly.GetExecutingAssembly.ManifestModule.Name.Replace("exe", sNombreArchivo)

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

                vLog.EscribirErrores("LeerEmbebido 5 Error " + sError)

                Return String.Empty
            End Try
        End Function

        Private Function LeerConfiguraciones(ByRef lListaSociedades As List(Of DatosSociedad), ByRef sError As String) As Boolean

            Dim xmlDoc As XmlDocument
            Dim xmlTiempoEjecucion As XmlNodeList
            Dim xmlSociedades As XmlNodeList
            Dim xmlComponente As XmlNode
            Dim oSociedad As DatosSociedad

            Try
                xmlDoc = New XmlDocument
                xmlDoc.Load("C:\Bexap\BXP_TareaTimbradoIM\Config.xml")

                'Actualizamos el tiempo de ejecución del timbrado
                xmlTiempoEjecucion = xmlDoc.GetElementsByTagName("TiempoEjecucion")

                xmlComponente = xmlTiempoEjecucion.Item(0).FirstChild



                xmlSociedades = xmlDoc.GetElementsByTagName("Sociedad")

                For Each xmlSociedad As XmlNode In xmlSociedades
                    oSociedad = New DatosSociedad

                    oSociedad.TipoServidor = xmlSociedad.Item("TipoServidor").InnerText.Trim
                    oSociedad.Servidor = xmlSociedad.Item("ServidorBD").InnerText.Trim
                    oSociedad.BaseDatos = xmlSociedad.Item("BaseDatos").InnerText.Trim
                    oSociedad.UsuarioBD = xmlSociedad.Item("UsuarioBD").InnerText.Trim
                    oSociedad.PasswordBD = xmlSociedad.Item("PasswordBD").InnerText.Trim
                    oSociedad.UsuarioSAP = xmlSociedad.Item("UsuarioSAP").InnerText.Trim
                    oSociedad.PasswordSAP = xmlSociedad.Item("PasswordSAP").InnerText.Trim

                    lListaSociedades.Add(oSociedad)
                Next

                Return True
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                vLog.EscribirErrores("LeerConfiguraciones 5 Error " + sError)

                Return False
            End Try
        End Function

        Private Function ConectarSociedad(ByRef sboSociedad As SAPbobsCOM.Company, ByRef oDatosSociedad As DatosSociedad, ByRef sError As String) As Boolean

            Dim iError As Integer

            Try
                'Si ya hay una conexión la deshacemos y cambiamos
                If sboSociedad IsNot Nothing Then
                    If sboSociedad.Connected Then
                        If sboSociedad.InTransaction Then
                            sboSociedad.EndTransaction(BoWfTransOpt.wf_Commit)
                        End If

                        sboSociedad.Disconnect()
                    End If
                End If

                'Inicializamos la conexión
                sboSociedad = New Company

                sboSociedad.DbServerType = BoDataServerTypes.dst_HANADB
                sboSociedad.Server = oDatosSociedad.Servidor.Trim

                sboSociedad.CompanyDB = oDatosSociedad.BaseDatos.Trim
                sboSociedad.UserName = oDatosSociedad.UsuarioSAP.Trim
                sboSociedad.Password = oDatosSociedad.PasswordSAP.Trim

                vLog.EscribirErrores("ConectarSociedad 5 Server " + oDatosSociedad.Servidor.Trim)
                vLog.EscribirErrores("ConectarSociedad 5 CompanyDB " + oDatosSociedad.BaseDatos.Trim)
                vLog.EscribirErrores("ConectarSociedad 5 UserName " + oDatosSociedad.UsuarioSAP.Trim)
                vLog.EscribirErrores("ConectarSociedad 5 Password " + oDatosSociedad.PasswordSAP.Trim)


                If sboSociedad.Connect <> 0 Then
                    sboSociedad.GetLastError(iError, sError)

                    vLog.EscribirErrores("ConectarSociedad 6 " + sError)

                    Throw New Exception(String.Format("{0}: {1}", iError.ToString, sError))

                    Return False
                Else
                    vLog.EscribirErrores("ConectarSociedad 7 ")
                End If

                Return True
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                vLog.EscribirErrores("ConectarSociedad 5 Error " + sError)

                Return False
            End Try
        End Function

        Private Function RecuperarDocumentosATimbrar(ByRef sboSociedad As SAPbobsCOM.Company, ByRef lListaDocumentos As List(Of DatosDocumento), ByRef sError As String) As Boolean

            Dim iIndice As Integer
            Dim sQuery As String
            Dim sboConsulta As Recordset = Nothing
            Dim oDatosDocumento As DatosDocumento

            Try
                'Recuperamos la consulta para validar si el timbrado por servicio esta activo
                sQuery = LeerEmbebido("ObtenerServicioActivo.sql")

                vLog.EscribirErrores("RecuperarDocumentosATimbrar ObtenerServicioActivo - " + sQuery)

                sboConsulta = sboSociedad.GetBusinessObject(BoObjectTypes.BoRecordset)

                sboConsulta.DoQuery(sQuery)

                'If sboConsulta.Fields.Item("Activo").Value = "N" Then
                '    Return True
                'End If

                lListaDocumentos.Clear()

                'Recuperamos la consulta para recuperar los documentos pendientes de timbrar
                sQuery = LeerEmbebido("ObtenerDocumentosATimbrar.sql")

                vLog.EscribirErrores("RecuperarDocumentosATimbrar ObtenerDocumentosATimbrar - " + sQuery)

                sboConsulta = sboSociedad.GetBusinessObject(BoObjectTypes.BoRecordset)

                sboConsulta.DoQuery(sQuery)

                If sboConsulta.RecordCount > 0 Then
                    sboConsulta.MoveFirst()

                    For iIndice = 0 To sboConsulta.RecordCount - 1
                        oDatosDocumento = New DatosDocumento

                        oDatosDocumento.DocEntryCFDI = sboConsulta.Fields.Item("DocEntryCFDI").Value.ToString.Trim
                        oDatosDocumento.PAC = sboConsulta.Fields.Item("PAC").Value.ToString.Trim
                        oDatosDocumento.ModoTimbrado = sboConsulta.Fields.Item("ModoTimbrado").Value.ToString.Trim
                        oDatosDocumento.EstadoTimbrado = sboConsulta.Fields.Item("EstadoTimbrado").Value.ToString.Trim
                        oDatosDocumento.TipoDocOrigen = sboConsulta.Fields.Item("TipoDoc").Value.ToString.Trim
                        oDatosDocumento.DocEntryDocOrigen = sboConsulta.Fields.Item("DocEntryDoc").Value.ToString.Trim
                        oDatosDocumento.DocNumDocOrigen = sboConsulta.Fields.Item("DocNumDoc").Value.ToString.Trim

                        lListaDocumentos.Add(oDatosDocumento)

                        sboConsulta.MoveNext()
                    Next
                End If

                Return True
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                vLog.EscribirErrores("RecuperarDocumentosATimbrar 5 Error " + sError)

                Return False
            Finally
                LiberaObjeto(sboConsulta)
            End Try
        End Function

        Private Function MandarTimbrarDocumento(ByRef sboSociedad As SAPbobsCOM.Company, ByRef oDocumento As DatosDocumento, ByRef sError As String) As Boolean

            Dim oTimbrado As BXP_TimbradoInvoiceManager.BXP.TimbrarCFDI

            vLog.EscribirErrores("Procesar Documentos timbrado 1")

            Try
                vLog.EscribirErrores("Procesar Documentos timbrado 2")

                oTimbrado = New BXP_TimbradoInvoiceManager.BXP.TimbrarCFDI(sboSociedad, Nothing, 1, "")

                vLog.EscribirErrores("Procesar Documentos timbrado 3")

                oTimbrado.DocEntryCFDI = oDocumento.DocEntryCFDI
                oTimbrado.DocEntryDoc = oDocumento.DocEntryDocOrigen
                oTimbrado.DocNumDoc = oDocumento.DocNumDocOrigen
                oTimbrado.PAC = oDocumento.PAC
                oTimbrado.Modo = oDocumento.ModoTimbrado

                vLog.EscribirErrores("Procesar Documentos timbrado 4")

                Select Case oDocumento.TipoDocOrigen
                    Case "FD"
                        oTimbrado.TipoDoc = 13
                    Case "NC"
                        oTimbrado.TipoDoc = 14
                    Case "NC"
                        oTimbrado.TipoDoc = 15
                    Case "PG"
                        oTimbrado.TipoDoc = 24
                    Case "TS"
                        oTimbrado.TipoDoc = 67
                    Case Else
                        sError = "Este documento no esta soportado, contacte a desarrollo"

                        Return False
                End Select

                vLog.EscribirErrores("Procesar Documentos timbrado 5")

                'Limpiamos la variable de error de posibles errores en documentos anteriores
                sError = String.Empty

                vLog.EscribirErrores("Procesar Documentos timbrado 6")

                If Not oTimbrado.ProcesarTimbrado(False, String.Empty, sError) Then
                    vLog.EscribirErrores("Procesar Documentos timbrado 8")
                    If Not oTimbrado.GuardarError(False, String.Empty, sError) Then

                        vLog.EscribirErrores("Procesar Documentos timbrado 9")

                        Return False
                    End If
                End If

                vLog.EscribirErrores("Procesar Documentos timbrado 7")

                If sError <> String.Empty Then

                Else

                End If

                Return True
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                vLog.EscribirErrores("OnTimer 5 Error " + sError)

                Return False
            End Try
            Return True
        End Function


        Private Function LlevaRegistroCFDINC(ByRef sboSociedad As SAPbobsCOM.Company, ByVal sAccion As String, ByRef sError As String) As Boolean

            Dim iTipoObjetoSAP As Integer
            Dim iIdTimbrado As Integer
            Dim bTimbrarDocumentoActivo As Boolean
            Dim bTimbrar As Boolean
            'Dim sboDoc As Documents = Nothing
            'Dim sboPago As Payments = Nothing
            Dim oCFDI As BXP.CFDI

            Try

                vLog.EscribirErrores("LlevaRegistroCFDI - 0")

                Dim sQuery As String
                Dim sboConsulta As Recordset = Nothing

                vLog.EscribirErrores("LlevaRegistroCFDI - 2")

                'Obtenemos el objeto
                iTipoObjetoSAP = 14

                vLog.EscribirErrores("LlevaRegistroCFDI - 3")

                sQuery = "SELECT T0.""DocEntry"", T0.""DocNum"", T0.""U_BXP_INM_TIMB"", T0.""U_BXP_INM_DETM"" 
                          FROM ORIN T0 
                          WHERE ( T0.""U_BXP_INM_DETM"" IS NULL OR T0.""U_BXP_INM_DETM"" = '') 
                                AND T0.""DocDate"" >= '20260303'    
                                AND T0.""U_BXP_INM_ESTM"" = 'P' 
                                AND T0.""U_BXP_INM_TIMB"" = 'Y' 
                                AND T0.""CANCELED"" = 'N' 
                                AND NOT T0.""DataSource"" = 'I' 
                                AND T0.""U_IDev"" IN ('POV', 'POE', 'BOE', 'ECOM', 'POS') 
                                AND ( T0.""U_SO1_02FOLIOOPER"" IS NULL OR T0.""U_SO1_02FOLIOOPER"" = '')  "

                vLog.EscribirErrores("LlevaRegistroCFDI - Query - " + sQuery)

                vLog.EscribirErrores("LlevaRegistroCFDI - 4")

                sboConsulta = sboSociedad.GetBusinessObject(BoObjectTypes.BoRecordset)

                vLog.EscribirErrores("LlevaRegistroCFDI - 5")

                sboConsulta.DoQuery(sQuery)

                vLog.EscribirErrores("LlevaRegistroCFDI - 6")

                'sboDoc = CType(sboSociedad.Sbo_DI.GetBusinessObject(DirectCast(iTipoObjetoSAP, BoObjectTypes)), Documents)

                For iIndice = 0 To sboConsulta.RecordCount - 1

                    vLog.EscribirErrores("LlevaRegistroCFDI - 0")

                    Select Case sAccion
                        Case "A"
                            iIdTimbrado = -1

                            If sboConsulta.Fields.Item("U_BXP_INM_TIMB").Value.ToString.Trim = "Y" Then
                                bTimbrarDocumentoActivo = True
                            End If
                        Case "U"
                            If sboConsulta.Fields.Item("U_BXP_INM_DETM").Value.ToString.Trim = String.Empty Then
                                'El documento ya existía pero aún no se generaba el registro de datos fiscales
                                iIdTimbrado = -1

                                If sboConsulta.Fields.Item("U_BXP_INM_TIMB").Value.ToString.Trim = "Y" Then
                                    bTimbrarDocumentoActivo = True
                                End If
                            Else
                                iIdTimbrado = Integer.Parse(sboConsulta.Fields.Item("U_BXP_INM_DETM").Value.ToString.Trim = String.Empty)
                            End If
                    End Select

                    'Inicializamos los datos de origen del CFDI
                    oCFDI = New BXP.CFDI

                    oCFDI.DocEntryCFDI = iIdTimbrado

                    oCFDI.DocEntryDoc = sboConsulta.Fields.Item("DocEntry").Value.ToString.Trim
                    oCFDI.DocNumDoc = sboConsulta.Fields.Item("DocNum").Value.ToString.Trim

                    oCFDI.TipoDoc = CFDI.TiposDoc.NC


                    'Mandamos generar los datos o a cargarlos
                    If iIdTimbrado = -1 Then

                        'Validamos si se manda a timbrar directamente
                        bTimbrar = True

                        Dim vPrincipal As New Principal(Nothing)
                        Dim sRutaAnexos As String

                        vPrincipal.Sbo_DI = sboSociedad

                        'sRutaAnexos = Funciones.Genericas.ObtenerDirectorioAccesoSAP(vPrincipal, Variables.Globales.ViasAcceso.Anexos, sError)
                        sRutaAnexos = "C:\Bexap\BXP_TareaTimbradoIM\"

                        'MostrarMensaje("sRutaAnexos " + sRutaAnexos, FormasMensajes.BarraEstado)

                        If sRutaAnexos = "E" Then
                            'MostrarMensaje(sError, FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Error)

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

                            Variables.Globales.RutaLog = String.Format("{0}\BXP_INM_EventLogs\BXP_{1}{2}{3}_{4}_log.txt", Funciones.Genericas.DirectorioExe, Date.Now.Year.ToString, Date.Now.Month.ToString, Date.Now.Day.ToString, "MOET_MX_NEW_LIVE")
                        End If




                        If Not oCFDI.AgregaRegistroCFDI(vPrincipal, bTimbrar, True, sError) Then
                            Return False
                        End If
                    Else

                        'oConexion.MostrarMensaje("Entra aqui CargaVentana ", BXP.Principal.FormasMensajes.BarraEstado)

                        'If Not oCFDI.CargaVentana(oConexion, sError) Then
                        '    Return False
                        'End If
                    End If

                    sboConsulta.MoveNext()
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
                'Funciones.Genericas.LiberaObjeto(oConexion, sboDoc)
                'Funciones.Genericas.LiberaObjeto(oConexion, sboPago)
            End Try
        End Function


        Private Function LlevaRegistroCFDIFC(ByRef sboSociedad As SAPbobsCOM.Company, ByVal sAccion As String, ByRef sError As String) As Boolean

            Dim iTipoObjetoSAP As Integer
            Dim iIdTimbrado As Integer
            Dim bTimbrarDocumentoActivo As Boolean
            Dim bTimbrar As Boolean
            'Dim sboDoc As Documents = Nothing
            'Dim sboPago As Payments = Nothing
            Dim oCFDI As BXP.CFDI

            Try

                vLog.EscribirErrores("LlevaRegistroCFDI - 0")

                Dim sQuery As String
                Dim sboConsulta As Recordset = Nothing

                vLog.EscribirErrores("LlevaRegistroCFDI - 2")

                'Obtenemos el objeto
                iTipoObjetoSAP = 14

                vLog.EscribirErrores("LlevaRegistroCFDI - 3")



                sQuery = "SELECT T0.""DocEntry"", T0.""DocNum"", T0.""U_BXP_INM_TIMB"", T0.""U_BXP_INM_DETM"" 
                          FROM OINV T0 
                          WHERE ( T0.""U_BXP_INM_DETM"" IS NULL OR T0.""U_BXP_INM_DETM"" = '') 
                                AND T0.""DocDate"" >= '20260303' 
                                AND T0.""U_BXP_INM_ESTM"" = 'P' 
                                AND T0.""U_BXP_INM_TIMB"" = 'Y' 
                                AND T0.""CANCELED"" = 'N' 
                                AND NOT T0.""DataSource"" = 'I' 
                                AND T0.""U_SO1_01RETAILONE"" = 'N'
                                AND T0.""U_IDev"" IN ('POV', 'POE', 'BOE', 'ECOM', 'POS') 
                                AND ( T0.""U_SO1_02FOLIOOPER"" IS NULL OR T0.""U_SO1_02FOLIOOPER"" = '')  "

                vLog.EscribirErrores("LlevaRegistroCFDI - Query - " + sQuery)

                vLog.EscribirErrores("LlevaRegistroCFDI - 4")

                sboConsulta = sboSociedad.GetBusinessObject(BoObjectTypes.BoRecordset)

                vLog.EscribirErrores("LlevaRegistroCFDI - 5")

                sboConsulta.DoQuery(sQuery)

                vLog.EscribirErrores("LlevaRegistroCFDI - 6")

                'sboDoc = CType(sboSociedad.Sbo_DI.GetBusinessObject(DirectCast(iTipoObjetoSAP, BoObjectTypes)), Documents)

                For iIndice = 0 To sboConsulta.RecordCount - 1

                    vLog.EscribirErrores("LlevaRegistroCFDI - 0")

                    Select Case sAccion
                        Case "A"
                            iIdTimbrado = -1

                            If sboConsulta.Fields.Item("U_BXP_INM_TIMB").Value.ToString.Trim = "Y" Then
                                bTimbrarDocumentoActivo = True
                            End If
                        Case "U"
                            If sboConsulta.Fields.Item("U_BXP_INM_DETM").Value.ToString.Trim = String.Empty Then
                                'El documento ya existía pero aún no se generaba el registro de datos fiscales
                                iIdTimbrado = -1

                                If sboConsulta.Fields.Item("U_BXP_INM_TIMB").Value.ToString.Trim = "Y" Then
                                    bTimbrarDocumentoActivo = True
                                End If
                            Else
                                iIdTimbrado = Integer.Parse(sboConsulta.Fields.Item("U_BXP_INM_DETM").Value.ToString.Trim = String.Empty)
                            End If
                    End Select

                    'Inicializamos los datos de origen del CFDI
                    oCFDI = New BXP.CFDI

                    oCFDI.DocEntryCFDI = iIdTimbrado

                    oCFDI.DocEntryDoc = sboConsulta.Fields.Item("DocEntry").Value.ToString.Trim
                    oCFDI.DocNumDoc = sboConsulta.Fields.Item("DocNum").Value.ToString.Trim

                    oCFDI.TipoDoc = CFDI.TiposDoc.FD


                    'Mandamos generar los datos o a cargarlos
                    If iIdTimbrado = -1 Then

                        'Validamos si se manda a timbrar directamente
                        bTimbrar = True

                        Dim vPrincipal As New Principal(Nothing)
                        Dim sRutaAnexos As String

                        vPrincipal.Sbo_DI = sboSociedad

                        'sRutaAnexos = Funciones.Genericas.ObtenerDirectorioAccesoSAP(vPrincipal, Variables.Globales.ViasAcceso.Anexos, sError)
                        sRutaAnexos = "C:\Bexap\BXP_TareaTimbradoIM\"

                        'MostrarMensaje("sRutaAnexos " + sRutaAnexos, FormasMensajes.BarraEstado)

                        If sRutaAnexos = "E" Then
                            'MostrarMensaje(sError, FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Error)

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

                            Variables.Globales.RutaLog = String.Format("{0}\BXP_INM_EventLogs\BXP_{1}{2}{3}_{4}_log.txt", Funciones.Genericas.DirectorioExe, Date.Now.Year.ToString, Date.Now.Month.ToString, Date.Now.Day.ToString, "MOET_MX_NEW_LIVE")
                        End If




                        If Not oCFDI.AgregaRegistroCFDI(vPrincipal, bTimbrar, True, sError) Then
                            Return False
                        End If
                    Else

                        'oConexion.MostrarMensaje("Entra aqui CargaVentana ", BXP.Principal.FormasMensajes.BarraEstado)

                        'If Not oCFDI.CargaVentana(oConexion, sError) Then
                        '    Return False
                        'End If
                    End If

                    sboConsulta.MoveNext()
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
                'Funciones.Genericas.LiberaObjeto(oConexion, sboDoc)
                'Funciones.Genericas.LiberaObjeto(oConexion, sboPago)
            End Try
        End Function


    End Module

End Namespace