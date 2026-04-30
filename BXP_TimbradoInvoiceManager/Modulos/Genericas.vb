Imports System.IO
Imports SAPbouiCOM
Imports SAPbobsCOM
Imports System.Threading
Imports System.Reflection
Imports SupportSAP

Imports CrystalDecisions.CrystalReports.Engine
Imports CrystalDecisions.Shared

Namespace Funciones.Genericas
    Module Genericas
#Region "Funciones"
        Public Sub MostrarMensaje(ByVal sTexto As String, ByVal eFormaMensaje As Variables.Globales.FormasMensajes, Optional ByVal eTipoMensaje As BoStatusBarMessageType = BoStatusBarMessageType.smt_Success, Optional ByVal eTiempo As BoMessageTime = BoMessageTime.bmt_Short)
            Try
                Dim oLog As Log = New Log()

                oLog.EscribirErrores("Log Motrsrar Mensaje " + sTexto)

            Catch ex As Exception

            End Try
        End Sub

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

                MostrarMensaje(sError, Variables.Globales.FormasMensajes.BarraEstado, BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Public Function LeerEmbebido(ByVal sNombreArchivo As String) As String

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

                MostrarMensaje(sError, Variables.Globales.FormasMensajes.CajaTexto, BoStatusBarMessageType.smt_Error)

                Return String.Empty
            End Try
        End Function


        Public Function LeerEmbebido2(ByVal sNombreArchivo As String) As String

            Dim sContenido As String
            Dim sRecurso As String
            Dim sError As String = String.Empty

            Try
                'sRecurso = Assembly.GetExecutingAssembly.ManifestModule.Name.Replace("dll", sNombreArchivo)

                'Recuperamos el contenido del recurso incrustado
                Using srLector As New StreamReader(Assembly.GetExecutingAssembly().GetManifestResourceStream(sNombreArchivo))
                    sContenido = srLector.ReadToEnd()
                End Using

                Return sContenido
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                MostrarMensaje(sError, Variables.Globales.FormasMensajes.CajaTexto, BoStatusBarMessageType.smt_Error)

                Return String.Empty
            End Try
        End Function


        Public Function LeerQuery(ByVal sNombreArchivo As String) As SupportLayer.ST.ConsultaSQL

            Dim datos As SupportLayer.UI.Queries

            If IsNothing(Variables.Globales.DI_API) Then Return Nothing

            datos = New SupportLayer.UI.Queries(SupportLayer.UI.RepositoryType.FileXML, "Consultas\TimbradoIM.xml")
            If Not datos.LoadQueries(True) Then Throw datos.Exception

            Return datos.GetQuery(Variables.Globales.DI_API.DbServerType.ToString(), sNombreArchivo).Clone()

        End Function

        Public Function ObtenerDirectorioAccesoSAP(ByVal eViaAcceso As Variables.Globales.ViasAcceso, ByRef sError As String) As String

            Dim sDirectorioSAP As String
            Dim sQuery As SupportLayer.ST.ConsultaSQL
            Dim sboConsulta As Recordset = Nothing

            Try
                'Recuperamos la consulta
                sQuery = LeerQuery("BXP_ObtenerViasAccesoSAP.sql")

                'Corremos la consulta
                sboConsulta = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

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
                LiberaObjeto(sboConsulta)
            End Try
        End Function

        Public Function ColocaDecimales_StrToStr(ByVal iDecimales As Integer, ByVal sValor As String, ByRef sError As String) As String

            Dim dValor As Double
            Dim sResultado As String
            Dim sFormato As String

            Try
                'Validamos que no tenga comas
                sResultado = sValor.Trim.Replace(",", String.Empty)

                'Funciones.Genericas.MostrarMensaje("ColocaDecimales_StrToStr 1 - " + sResultado, Variables.Globales.FormasMensajes.BarraEstado)

                'Obtenemos el double
                If Not Double.TryParse(sResultado, dValor) Then
                    Throw New Exception("No se logró manipular el número de decimales, contacte a desarrollo")
                End If

                'Funciones.Genericas.MostrarMensaje("ColocaDecimales_StrToStr 2 - " + dValor.ToString, Variables.Globales.FormasMensajes.BarraEstado)

                'Redondeamos
                'dValor = Math.Round(dValor, iDecimales, MidpointRounding.AwayFromZero)

                dValor = Math.Round(dValor, iDecimales)

                'Funciones.Genericas.MostrarMensaje("ColocaDecimales_StrToStr 3 - " + dValor.ToString, Variables.Globales.FormasMensajes.BarraEstado)

                'Generamos el formato
                sFormato = String.Format("#0.{0}", New String("0"c, iDecimales))

                'Funciones.Genericas.MostrarMensaje("ColocaDecimales_StrToStr 4 - " + sFormato, Variables.Globales.FormasMensajes.BarraEstado)

                'Damos formato final
                sResultado = dValor.ToString(sFormato)

                'Funciones.Genericas.MostrarMensaje("ColocaDecimales_StrToStr 5- " + sResultado, Variables.Globales.FormasMensajes.BarraEstado)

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

        Public Function GenerarReporte(ByVal RutaRPT As String, ByVal sNombreParametro As String(), ByVal sValorParametro As String(), ByVal sNombreArchivo As String, ByRef sError As String, ByVal sRutaArchivo As String) As String

            Dim sDirectorioArchivo As String = String.Empty
            Dim sServidor As String
            Dim sBaseDatos As String
            Dim sUsuarioBD As String
            Dim sPasswordBD As String
            Dim sQuery As SupportLayer.ST.ConsultaSQL
            Dim sDriver As String
            Dim sboConsulta As Recordset = Nothing
            Dim reporteCR As CrystalSAP.UI.Reporte
            Dim dbInfo As CrystalSAP.ST.DBInfo
            Dim parameters As List(Of KeyValuePair(Of String, String))
            Dim strConnection As String

            Dim sboReporte As New CrystalDecisions.CrystalReports.Engine.ReportDocument()
            Dim sboDirectorio As CrystalDecisions.Shared.DiskFileDestinationOptions
            Dim sboInfoConexion As CrystalDecisions.Shared.NameValuePairs2

            Try
                'Llevamos reporte a ruta en %Temp%
                'sRutaReporte = ExtraeReporte(sCodigoReporte, sError)

                Funciones.Genericas.MostrarMensaje("Generando RutaRPT 2 " + RutaRPT, Variables.Globales.FormasMensajes.BarraEstado)
                Funciones.Genericas.MostrarMensaje("Generando sNombreArchivo 2 " + sNombreArchivo, Variables.Globales.FormasMensajes.BarraEstado)
                Funciones.Genericas.MostrarMensaje("Generando sRutaArchivo 2 " + sRutaArchivo, Variables.Globales.FormasMensajes.BarraEstado)

                If sError <> String.Empty Then Return String.Empty

                sboReporte.Load(RutaRPT)

                Funciones.Genericas.MostrarMensaje("Generando PDF 1", Variables.Globales.FormasMensajes.BarraEstado)

                sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCredencialesBD.sql")

                Funciones.Genericas.MostrarMensaje("Generando PDF RUTA " + RutaRPT, Variables.Globales.FormasMensajes.BarraEstado)

                sboConsulta = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                sboConsulta.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                If sboConsulta.RecordCount = 0 Then Throw New Exception("No se recuperaron las credenciales de la base de datos.")

                'Funciones.Genericas.MostrarMensaje("Generando RutaRPT 2 " + RutaRPT, Variables.Globales.FormasMensajes.BarraEstado)
                'Funciones.Genericas.MostrarMensaje("Generando sNombreArchivo 2 " + sNombreArchivo, Variables.Globales.FormasMensajes.BarraEstado)
                'Funciones.Genericas.MostrarMensaje("Generando sRutaArchivo 2 " + sRutaArchivo, Variables.Globales.FormasMensajes.BarraEstado)

                If Variables.Globales.DI_API.DbServerType = BoDataServerTypes.dst_HANADB Then
                    sDriver = IIf(Environment.Is64BitProcess, "B1CRHPROXY", "B1CRHPROXY32")
                ElseIf Variables.Globales.DI_API.DbServerType.ToString().Contains("dst_MSSQL") Then
                    sDriver = "SQL Server"
                Else
                    Throw New Exception(String.Format("Tipo de servidor '{0}' no soportado.", Variables.Globales.DI_API.DbServerType.ToString()))
                End If

                sServidor = Variables.Globales.DI_API.Server

                Dim sServ As String = ""
                Dim sDATABASENAME As String = ""

                sBaseDatos = Variables.Globales.DI_API.CompanyDB
                sUsuarioBD = sboConsulta.Fields.Item("USUARIO").Value.ToString
                sPasswordBD = sboConsulta.Fields.Item("PASSWORD").Value.ToString

                If Not sServidor.Contains("@") Then
                    Funciones.Genericas.MostrarMensaje("PDF - 1", Variables.Globales.FormasMensajes.BarraEstado)
                    strConnection = String.Format("DRIVER={0};UID={1};PWD={2};SERVERNODE={3};DATABASE={4}", "{" + sDriver + "}", sUsuarioBD, sPasswordBD, sServidor, sBaseDatos)
                Else
                    Funciones.Genericas.MostrarMensaje("PDF - 2", Variables.Globales.FormasMensajes.BarraEstado)
                    Dim posicion As Integer = sServidor.IndexOf("@")
                    sServ = (If((posicion > -1), sServidor.Substring(posicion + 1), sServidor))
                    sDATABASENAME = (If((posicion > -1), sServidor.Substring(0, posicion), String.Empty))
                    strConnection = String.Format("DRIVER={0};UID={1};PWD={2};SERVERNODE={3};DATABASENAME={4};DATABASE={5}", "{" + sDriver + "}", sUsuarioBD, sPasswordBD, sServ, sDATABASENAME, sBaseDatos)
                End If

                Funciones.Genericas.MostrarMensaje("PDF strConnection - " + strConnection, Variables.Globales.FormasMensajes.BarraEstado)
                Funciones.Genericas.MostrarMensaje("PDF sServidor - " + sServidor, Variables.Globales.FormasMensajes.BarraEstado)
                Funciones.Genericas.MostrarMensaje("PDF sBaseDatos - " + sBaseDatos, Variables.Globales.FormasMensajes.BarraEstado)
                Funciones.Genericas.MostrarMensaje("PDF sUsuarioBD - " + sUsuarioBD, Variables.Globales.FormasMensajes.BarraEstado)
                Funciones.Genericas.MostrarMensaje("PDF sPasswordBD - " + sPasswordBD, Variables.Globales.FormasMensajes.BarraEstado)
                Funciones.Genericas.MostrarMensaje("PDF sRutaArchivo - " + sRutaArchivo, Variables.Globales.FormasMensajes.BarraEstado)



                Dim logonProps2 As NameValuePairs2 = sboReporte.DataSourceConnections(0).LogonProperties

                logonProps2.Set("Provider", sDriver)
                logonProps2.Set("Connection String", strConnection)

                sboReporte.DataSourceConnections(0).SetConnection(sServidor, sBaseDatos, False)
                sboReporte.DataSourceConnections(0).SetLogon(sUsuarioBD, sPasswordBD)

                For Each subr As ReportDocument In sboReporte.Subreports
                    For Each conn As CrystalDecisions.Shared.IConnectionInfo In subr.DataSourceConnections
                        conn.SetConnection(sServidor, sBaseDatos, False)
                        conn.SetLogon(sUsuarioBD, sPasswordBD)
                    Next
                Next

                sboReporte.ParameterFields(0).DefaultValues.Clear()

                For iIndiceReporte = 0 To sNombreParametro.Length - 1
                    Funciones.Genericas.MostrarMensaje("PDF sNombreParametro - " + sNombreParametro(iIndiceReporte), Variables.Globales.FormasMensajes.BarraEstado)
                    Funciones.Genericas.MostrarMensaje("PDF sValorParametro - " + sValorParametro(iIndiceReporte), Variables.Globales.FormasMensajes.BarraEstado)
                    sboReporte.SetParameterValue(sNombreParametro(iIndiceReporte), sValorParametro(iIndiceReporte))
                Next

                If IO.File.Exists(sRutaArchivo) Then
                    IO.File.Delete(sRutaArchivo)
                End If

                sboReporte.ExportToDisk(ExportFormatType.PortableDocFormat, sRutaArchivo)
                sboReporte.Close()

                'Funciones.Genericas.MostrarMensaje("Generando PDF 3", Variables.Globales.FormasMensajes.BarraEstado)

                'parameters = New List(Of KeyValuePair(Of String, String))
                'For index = 0 To sNombreParametro.Length - 1
                '    parameters.Add(New KeyValuePair(Of String, String)(sNombreParametro(index), sValorParametro(index)))
                'Next

                'Funciones.Genericas.MostrarMensaje("Generando PDF 4", Variables.Globales.FormasMensajes.BarraEstado)

                'dbInfo = New CrystalSAP.ST.DBInfo(sDriver, sServidor, sBaseDatos, sUsuarioBD, sPasswordBD, Variables.Globales.DI_API.DbServerType = BoDataServerTypes.dst_HANADB)

                'Funciones.Genericas.MostrarMensaje("strConnection - " + dbInfo.ConnectionString, Variables.Globales.FormasMensajes.BarraEstado)

                'reporteCR = New CrystalSAP.UI.Reporte(RutaRPT, dbInfo, parameters)

                'Funciones.Genericas.MostrarMensaje("Generando PDF 5", Variables.Globales.FormasMensajes.BarraEstado)

                'System.IO.Directory.CreateDirectory(System.IO.Path.GetDirectoryName(sRutaArchivo))
                'If IO.File.Exists(sRutaArchivo) Then IO.File.Delete(sRutaArchivo)
                'If Not reporteCR.CrearPDF(sRutaArchivo) Then Throw reporteCR.Exception

                Return sDirectorioArchivo
            Catch ex As Exception

                Funciones.Genericas.MostrarMensaje("Generando Error " + ex.Message, Variables.Globales.FormasMensajes.BarraEstado)

                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                Return String.Empty
            Finally
                Funciones.Genericas.LiberaObjeto(sboConsulta)
            End Try
        End Function

        Private Function ExtraeReporte(ByVal sCodigoReporte As String, ByRef sError As String) As String

            Dim sRutaReporte As String
            Dim fsEscritorRPT As FileStream
            Dim bContenido As Byte()
            Dim sboServicioGeneral As CompanyService = Nothing
            Dim sboServicioLayout As ReportLayoutsService = Nothing
            Dim sboParametros As ReportLayoutParams = Nothing
            Dim sboReporte As ReportLayout = Nothing
            Dim sboParametrosBlob As BlobParams = Nothing
            Dim sboLlaveSegmento As BlobTableKeySegment = Nothing
            Dim sboBlob As Blob = Nothing


            Try
                sRutaReporte = String.Format("{0}{1}{3}{2}{4}.rpt", Path.GetTempPath, sCodigoReporte, Guid.NewGuid().ToString, "{", "}")

                sboServicioGeneral = Variables.Globales.DI_API.GetCompanyService()
                sboServicioLayout = CType(sboServicioGeneral.GetBusinessService(ServiceTypes.ReportLayoutsService), ReportLayoutsService)

                sboParametros = CType(sboServicioLayout.GetDataInterface(ReportLayoutsServiceDataInterfaces.rlsdiReportLayoutParams), ReportLayoutParams)
                sboParametros.LayoutCode = sCodigoReporte

                'Obtener el objeto del layout que deseamos con el código.
                sboReporte = sboServicioLayout.GetReportLayout(sboParametros)

                'Obtener la tabla y campo.
                sboParametrosBlob = CType(sboServicioGeneral.GetDataInterface(SAPbobsCOM.CompanyServiceDataInterfaces.csdiBlobParams), BlobParams)
                sboParametrosBlob.Table = "RDOC"
                sboParametrosBlob.Field = "Template"

                'Obtenemos el registro para el blob 
                sboLlaveSegmento = sboParametrosBlob.BlobTableKeySegments.Add()
                sboLlaveSegmento.Name = "DocCode"
                sboLlaveSegmento.Value = sCodigoReporte

                'Obtenemos el Blob
                sboBlob = CType(sboServicioGeneral.GetDataInterface(CompanyServiceDataInterfaces.csdiBlob), Blob)
                sboBlob = sboServicioGeneral.GetBlob(sboParametrosBlob)

                'Sacamos el contenido
                bContenido = Convert.FromBase64String(sboBlob.Content)

                'Escribimos el contenido
                fsEscritorRPT = New FileStream(sRutaReporte, System.IO.FileMode.Create)

                fsEscritorRPT.Write(bContenido, 0, bContenido.Length)
                fsEscritorRPT.Close()

                Return sRutaReporte
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                Return String.Empty
            Finally
                LiberaObjeto(sboServicioGeneral)
                LiberaObjeto(sboServicioLayout)
                LiberaObjeto(sboParametros)
                LiberaObjeto(sboReporte)
                LiberaObjeto(sboParametrosBlob)
                LiberaObjeto(sboLlaveSegmento)
                LiberaObjeto(sboBlob)
            End Try
        End Function
#End Region

#Region "Propiedades"

#End Region
    End Module
End Namespace