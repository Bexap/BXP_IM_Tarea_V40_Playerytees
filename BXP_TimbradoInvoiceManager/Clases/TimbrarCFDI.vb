Imports System.IO
Imports SAPbobsCOM
Imports SAPbouiCOM
Imports System.Xml
Imports System.Text
Imports System.Reflection
Imports SupportSAP

Namespace BXP
    Public Class TimbrarCFDI

#Region "Atributos"
        Private iDocEntryCFDI As Integer
        Private iDocEntryDocumento As Integer
        Private iDocNumDocumento As Integer
        Private sPACTimbrado As String
        Private sModoTimbrado As String
        Private eTipoDoc As TiposDoc

        Private sSerie As String

        Public Enum TiposDoc
            FD = 13
            FA = 203
            NC = 14
            CP = 15
            PG = 24
            TS = 67
            SA = 60
        End Enum
#End Region

#Region "Constructor"
        Public Sub New(ByVal sboDI As SAPbobsCOM.Company, ByVal sboUI As Application, ByVal iOrigen As Integer, ByVal sRutaLog As String)
            Dim sError As String = String.Empty

            Try
                'Inicializamos variables globales
                Variables.Globales.RutaLog = sRutaLog

                Variables.Globales.DI_API = sboDI

                Variables.Globales.UI_API = sboUI

                Select Case iOrigen
                    Case 0
                        Variables.Globales.Sistema_Origen = Variables.Globales.Origenes.AddOn
                    Case 1
                        Variables.Globales.Sistema_Origen = Variables.Globales.Origenes.Servicio
                    Case 2
                        Variables.Globales.Sistema_Origen = Variables.Globales.Origenes.MonitorDocumentos
                End Select

                Variables.Globales.CadenaMensaje = New StringBuilder

            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                Throw New Exception(sError)
            End Try
        End Sub
#End Region

#Region "Métodos"
        Public Function GuardarError(ByVal bVentanaAbierta As Boolean, ByVal sFormaUID As String, ByRef sError As String) As Boolean

            Dim sboForma As Form = Nothing
            Dim sboServicioCmpn As CompanyService = Nothing
            Dim sboServicioGnrl As GeneralService = Nothing
            Dim sboData As GeneralData = Nothing
            Dim sboParametrosGnrls As GeneralDataParams = Nothing

            Try
                Funciones.Genericas.MostrarMensaje("Guardando error en documento", Variables.Globales.FormasMensajes.BarraEstado, BoStatusBarMessageType.smt_Warning)

                If bVentanaAbierta Then
                    'Recuperamos la forma
                    sboForma = Variables.Globales.DI_API.Forms.Item(sFormaUID)

                    'Escribimos el error y actializamos estado del documento
                    CType(sboForma.Items.Item("etError").Specific, EditText).Value = sError
                    CType(sboForma.Items.Item("cbEstado").Specific, ComboBox).Select("E", BoSearchKey.psk_ByValue)

                    'En teoría el form en automático se ponga en modo update, si no lo esta lo mandamos
                    If sboForma.Mode <> BoFormMode.fm_UPDATE_MODE Then
                        sboForma.Mode = BoFormMode.fm_UPDATE_MODE
                    End If

                    'Mandamos actualizar
                    sboForma.Items.Item("1").Click(BoCellClickType.ct_Regular)
                Else
                    'Obtenemos el company service
                    sboServicioCmpn = Variables.Globales.DI_API.GetCompanyService()

                    'Obtenemos el UDO mediante el Code
                    sboServicioGnrl = sboServicioCmpn.GetGeneralService("BXP_INM_CFDI_HEADER")

                    'Inicializamos parametros para buscar el registro
                    sboParametrosGnrls = sboServicioGnrl.GetDataInterface(GeneralServiceDataInterfaces.gsGeneralDataParams)
                    sboParametrosGnrls.SetProperty("DocEntry", iDocEntryCFDI)

                    'Obtenemos el registro
                    sboData = sboServicioGnrl.GetByParams(sboParametrosGnrls)

                    If Not IsNothing(sboData) Then
                        'Actualizamos el registro
                        sboData.SetProperty("U_BXP_INM_ERRO", sError)
                        sboData.SetProperty("U_BXP_INM_EDOC", "E")

                        sboServicioGnrl.Update(sboData)
                    Else
                        Throw New Exception("Ocurrió un error al obtener el registro del CFDI, contacte a desarrollo")
                    End If
                End If

                Return True
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                Funciones.Genericas.MostrarMensaje(sError, Variables.Globales.FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Error)

                Return False
            Finally
                Funciones.Genericas.LiberaObjeto(sboForma)
                Funciones.Genericas.LiberaObjeto(sboServicioCmpn)
                Funciones.Genericas.LiberaObjeto(sboServicioGnrl)
                Funciones.Genericas.LiberaObjeto(sboData)
                Funciones.Genericas.LiberaObjeto(sboParametrosGnrls)
            End Try
        End Function

        Public Function ProcesarTimbrado(ByVal bVentanaCargada As Boolean, ByVal sFormaUID As String, ByRef sError As String) As Boolean

            Dim vLog As Log = New Log()

            vLog.EscribirErrores("Procesar Documentos timbrado 2")

            Dim sNombreXMLTemp As String
            Dim sNombreXMLTimbrado As String
            Dim sNombreXMLAddenda As String
            Dim sNombrePDF As String
            Dim sRutaSAP As String
            Dim sRutaTemp As String
            Dim sRutaTimbrado As String
            Dim sRutaAddenda As String
            Dim sDirectorioTemp As String
            Dim sDirectorioTimbrado As String
            Dim sDirectorioAddenda As String
            Dim sPAC As String
            Dim sModo As String
            Dim xmlDocumento As XmlDocument = Nothing
            Dim sboForma As Form = Nothing

            Dim FechaTimbrado As String = ""

            Dim RutaRPT As String = ""

            Dim TipoAux As String
            Dim sDocEntryDoc As String = ""
            Dim sTipoDoc As String = ""

            vLog.EscribirErrores("Procesar Documentos timbrado 2 - 1")

            Try
                'Comprobación y creación de carpetas
                sRutaSAP = Funciones.Genericas.ObtenerDirectorioAccesoSAP(Variables.Globales.ViasAcceso.XML, sError)

                vLog.EscribirErrores("Procesar Documentos timbrado 2 - 2")

                If sRutaSAP = "E" Then
                    Return False
                End If

                vLog.EscribirErrores("Procesar Documentos timbrado 2 - 3")

                If sRutaSAP = String.Empty Then
                    sError = "La vía de acceso a XMLs no esta configurada, configurela en el menú de parametrizaciones generales"

                    Return False
                End If

                vLog.EscribirErrores("Procesar Documentos timbrado 2 - 4")

                If sRutaSAP.EndsWith("\") Then
                    sRutaSAP = sRutaSAP.Substring(0, sRutaSAP.Length - 1)
                End If

                vLog.EscribirErrores("Procesar Documentos timbrado 2 - 5")

                RutaRPT = sRutaSAP + "\"

                Funciones.Genericas.MostrarMensaje("Generando Timbrado 1 ", Variables.Globales.FormasMensajes.BarraEstado)

                vLog.EscribirErrores("Procesar Documentos timbrado 2 - 6")


                Dim sboConsultaTaxIdNum As Recordset = Nothing
                Dim sboConsultaHeader As Recordset = Nothing

                Dim sboRevisarTimbrado As Recordset = Nothing

                Dim sQuery As SupportLayer.ST.ConsultaSQL

                vLog.EscribirErrores("Procesar Documentos timbrado 2 - 7")

                Funciones.Genericas.MostrarMensaje("Generando Timbrado 1 - 1 ", Variables.Globales.FormasMensajes.BarraEstado)

                vLog.EscribirErrores("Procesar Documentos timbrado 2 - 8")

                sQuery = Funciones.Genericas.LeerQuery("BXP_RevisarTimbrado.sql")

                vLog.EscribirErrores("Procesar Documentos timbrado 2 - 9")

                If bVentanaCargada Then

                    vLog.EscribirErrores("Procesar Documentos timbrado 2 - 10")

                    sboForma = Variables.Globales.UI_API.Forms.Item(sFormaUID)

                    Funciones.Genericas.MostrarMensaje("Generando Timbrado 1 - 4 ", Variables.Globales.FormasMensajes.BarraEstado)

                    sQuery.Value = sQuery.Value.Replace("@1", CType(sboForma.Items.Item("etDcEntOrg").Specific, EditText).Value.Trim)

                    Funciones.Genericas.MostrarMensaje("Generando Timbrado " + CType(sboForma.Items.Item("etDcEntOrg").Specific, EditText).Value.Trim, Variables.Globales.FormasMensajes.BarraEstado)

                    'CType(sboForma.Items.Item("etDcEntOrg").Specific, EditText).Value.Trim
                Else

                    vLog.EscribirErrores("Procesar Documentos timbrado 2 - 11")

                    Funciones.Genericas.MostrarMensaje("Generando Timbrado 1 - 5 ", Variables.Globales.FormasMensajes.BarraEstado)

                    sQuery.Value = sQuery.Value.Replace("@1", CStr(iDocEntryDocumento))

                    Funciones.Genericas.MostrarMensaje("Generando Timbrado " + CStr(iDocEntryDocumento), Variables.Globales.FormasMensajes.BarraEstado)

                    'CStr(iDocEntryDocumento)
                End If

                vLog.EscribirErrores("Procesar Documentos timbrado 2 - 12")

                Funciones.Genericas.MostrarMensaje("Generando Timbrado ", Variables.Globales.FormasMensajes.BarraEstado)

                sboRevisarTimbrado = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                sboRevisarTimbrado.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                sboRevisarTimbrado.MoveFirst()

                vLog.EscribirErrores("Procesar Documentos timbrado 2 - 13")

                If sboRevisarTimbrado.RecordCount > 0 Then
                    Funciones.Genericas.MostrarMensaje("Ya se ha timbrado el documento ", Variables.Globales.FormasMensajes.BarraEstado)
                    Return False
                Else


                    vLog.EscribirErrores("Procesar Documentos timbrado 2 - 14")

                End If


                Funciones.Genericas.MostrarMensaje("Generando Timbrado 2 ", Variables.Globales.FormasMensajes.BarraEstado)

                sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerTaxIdNum.sql")

                Funciones.Genericas.MostrarMensaje("Generando Timbrado 3 ", Variables.Globales.FormasMensajes.BarraEstado)

                sboConsultaTaxIdNum = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                sboConsultaTaxIdNum.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                sboConsultaTaxIdNum.MoveFirst()

                Funciones.Genericas.MostrarMensaje("Generando Timbrado 4 ", Variables.Globales.FormasMensajes.BarraEstado)

                Dim TaxIdNum As String = sboConsultaTaxIdNum.Fields.Item("TaxIdNum").Value.ToString.Trim

                Funciones.Genericas.MostrarMensaje("Generando Timbrado 5 ", Variables.Globales.FormasMensajes.BarraEstado)



                If bVentanaCargada Then

                    'Recuperamos el form

                    Dim Tipo As String


                    Funciones.Genericas.MostrarMensaje("Generando Timbrado 6 ", Variables.Globales.FormasMensajes.BarraEstado)

                    sboForma = Variables.Globales.UI_API.Forms.Item(sFormaUID)

                    sRutaTemp = String.Format("{0}\Temp_{1}{2}", sRutaSAP, CType(sboForma.Items.Item("etTipOrig").Specific, EditText).Value.Trim, CType(sboForma.Items.Item("etDcEntOrg").Specific, EditText).Value.Trim)

                    Tipo = CType(sboForma.Items.Item("etTipOrig").Specific, EditText).Value.Trim

                    Funciones.Genericas.MostrarMensaje("Generando Timbrado 7 ", Variables.Globales.FormasMensajes.BarraEstado)

                    sNombreXMLTemp = String.Format("{0}-{1}-{2}.xml", TaxIdNum, CType(sboForma.Items.Item("etSerieDoc").Specific, EditText).Value.Trim, CType(sboForma.Items.Item("etFolioDoc").Specific, EditText).Value.Trim)

                    Funciones.Genericas.MostrarMensaje("Generando Timbrado 8 ", Variables.Globales.FormasMensajes.BarraEstado)

                    sNombreXMLTimbrado = String.Format("{0}-{1}-{2}.xml", TaxIdNum, Tipo + "-" + CType(sboForma.Items.Item("etSerieDoc").Specific, EditText).Value.Trim, CType(sboForma.Items.Item("etFolioDoc").Specific, EditText).Value.Trim)

                    Funciones.Genericas.MostrarMensaje("Generando Timbrado 9 ", Variables.Globales.FormasMensajes.BarraEstado)

                    sNombreXMLAddenda = String.Format("{0}-{1}-{2}.xml", TaxIdNum, Tipo + "-" + CType(sboForma.Items.Item("etSerieDoc").Specific, EditText).Value.Trim, CType(sboForma.Items.Item("etFolioDoc").Specific, EditText).Value.Trim)
                    'sNombreXMLTemp = String.Format("{0}_E{1}_N{2}.xml", CType(sboForma.Items.Item("etTipOrig").Specific, EditText).Value.Trim, CType(sboForma.Items.Item("etDcEntOrg").Specific, EditText).Value.Trim, CType(sboForma.Items.Item("etFolioDoc").Specific, EditText).Value.Trim)

                    'sNombreXMLTimbrado = String.Format("{0}_E{1}_N{2}_T.xml", CType(sboForma.Items.Item("etTipOrig").Specific, EditText).Value.Trim, CType(sboForma.Items.Item("etDcEntOrg").Specific, EditText).Value.Trim, CType(sboForma.Items.Item("etFolioDoc").Specific, EditText).Value.Trim)

                    'sNombreXMLAddenda = String.Format("{0}_E{1}_N{2}_T.xml", CType(sboForma.Items.Item("etTipOrig").Specific, EditText).Value.Trim, CType(sboForma.Items.Item("etDcEntOrg").Specific, EditText).Value.Trim, CType(sboForma.Items.Item("etFolioDoc").Specific, EditText).Value.Trim)
                    sDocEntryDoc = CType(sboForma.Items.Item("etFolioDoc").Specific, EditText).Value.Trim

                    Funciones.Genericas.MostrarMensaje("Generando Timbrado 10 ", Variables.Globales.FormasMensajes.BarraEstado)

                    sPAC = CType(sboForma.Items.Item("etPACTimb").Specific, EditText).Value.Trim

                    sModo = CType(sboForma.Items.Item("cbModo").Specific, ComboBox).Selected.Value.Trim

                    FechaTimbrado = CType(sboForma.Items.Item("etFechaTim").Specific, EditText).Value.Trim

                    Funciones.Genericas.LiberaObjeto(sboForma)



                    If Tipo = "FD" Then
                        RutaRPT = RutaRPT + "RPT\" + "CFDI40_INV.RPT"
                        sTipoDoc = "INV"
                    ElseIf Tipo = "FA" Then
                        RutaRPT = RutaRPT + "RPT\" + "CFDI40_DPI.RPT"
                        sTipoDoc = "DPI"
                    ElseIf Tipo = "NC" Then
                        RutaRPT = RutaRPT + "RPT\" + "CFDI40_NC.RPT"
                        sTipoDoc = "RIN"
                    ElseIf Tipo = "CP" Then
                        RutaRPT = RutaRPT + "RPT\" + "CFDI40_CP.RPT"
                        sTipoDoc = "DLN"
                    ElseIf Tipo = "TS" Then
                        RutaRPT = RutaRPT + "RPT\" + "CFDI40_TS.RPT"
                        sTipoDoc = "WTR"
                    ElseIf Tipo = "PG" Then
                        RutaRPT = RutaRPT + "RPT\" + "CFDI40_PAG.RPT"
                        sTipoDoc = "RCT"
                    ElseIf Tipo = "SA" Then
                        RutaRPT = RutaRPT + "RPT\" + "CFDI40_TS.RPT"
                        sTipoDoc = "IGE"
                    End If

                    TipoAux = Tipo

                Else

                    Funciones.Genericas.MostrarMensaje("Generando Timbrado 5 - 1 ", Variables.Globales.FormasMensajes.BarraEstado)

                    sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_Serie.sql")

                    Funciones.Genericas.MostrarMensaje("Generando Timbrado 5 - 1 - 1 ", Variables.Globales.FormasMensajes.BarraEstado)

                    If [Enum].GetName(GetType(TiposDoc), eTipoDoc).ToString = "FD" Then
                        Funciones.Genericas.MostrarMensaje("Generando Timbrado 5 - 2 ", Variables.Globales.FormasMensajes.BarraEstado)
                        sQuery.Value = sQuery.Value.Replace("@TO", "INV")
                        sTipoDoc = "INV"
                    ElseIf [Enum].GetName(GetType(TiposDoc), eTipoDoc).ToString = "FA" Then
                        Funciones.Genericas.MostrarMensaje("Generando Timbrado 5 - 2 ", Variables.Globales.FormasMensajes.BarraEstado)
                        sQuery.Value = sQuery.Value.Replace("@TO", "DPI")
                        sTipoDoc = "DPI"
                    ElseIf [Enum].GetName(GetType(TiposDoc), eTipoDoc).ToString = "CP" Then
                        Funciones.Genericas.MostrarMensaje("Generando Timbrado 5 - 3 ", Variables.Globales.FormasMensajes.BarraEstado)
                        sQuery.Value = sQuery.Value.Replace("@TO", "DLN")
                        sTipoDoc = "DLN"
                    ElseIf [Enum].GetName(GetType(TiposDoc), eTipoDoc).ToString = "TS" Then
                        Funciones.Genericas.MostrarMensaje("Generando Timbrado 5 - 4 ", Variables.Globales.FormasMensajes.BarraEstado)
                        sQuery.Value = sQuery.Value.Replace("@TO", "WTR")
                        sTipoDoc = "WTR"
                    ElseIf [Enum].GetName(GetType(TiposDoc), eTipoDoc).ToString = "SA" Then
                        Funciones.Genericas.MostrarMensaje("Generando Timbrado 5 - 5 ", Variables.Globales.FormasMensajes.BarraEstado)
                        sQuery.Value = sQuery.Value.Replace("@TO", "IGE")
                        sTipoDoc = "IGE"
                    ElseIf [Enum].GetName(GetType(TiposDoc), eTipoDoc).ToString = "NC" Then
                        Funciones.Genericas.MostrarMensaje("Generando Timbrado 5 - 6 ", Variables.Globales.FormasMensajes.BarraEstado)
                        sQuery.Value = sQuery.Value.Replace("@TO", "RIN")
                        sTipoDoc = "RIN"
                    ElseIf [Enum].GetName(GetType(TiposDoc), eTipoDoc).ToString = "PG" Then
                        Funciones.Genericas.MostrarMensaje("Generando Timbrado 5 - 7 ", Variables.Globales.FormasMensajes.BarraEstado)
                        sQuery.Value = sQuery.Value.Replace("@TO", "RCT")
                        sTipoDoc = "RCT"
                    End If

                    Funciones.Genericas.MostrarMensaje("Generando Timbrado 5 - 8 ", Variables.Globales.FormasMensajes.BarraEstado)

                    If [Enum].GetName(GetType(TiposDoc), eTipoDoc).ToString = "FD" Then
                        RutaRPT = RutaRPT + "RPT\" + "CFDI40_INV.RPT"
                    ElseIf [Enum].GetName(GetType(TiposDoc), eTipoDoc).ToString = "FA" Then
                        RutaRPT = RutaRPT + "RPT\" + "CFDI40_DPI.RPT"
                    ElseIf [Enum].GetName(GetType(TiposDoc), eTipoDoc).ToString = "CP" Then
                        RutaRPT = RutaRPT + "RPT\" + "CFDI40_CP.RPT"
                    ElseIf [Enum].GetName(GetType(TiposDoc), eTipoDoc).ToString = "TS" Then
                        RutaRPT = RutaRPT + "RPT\" + "CFDI40_TS.RPT"
                    ElseIf [Enum].GetName(GetType(TiposDoc), eTipoDoc).ToString = "NC" Then
                        RutaRPT = RutaRPT + "RPT\" + "CFDI40_NC.RPT"
                    ElseIf [Enum].GetName(GetType(TiposDoc), eTipoDoc).ToString = "PG" Then
                        RutaRPT = RutaRPT + "RPT\" + "CFDI40_PAG.RPT"
                    End If

                    Funciones.Genericas.MostrarMensaje("Generando Timbrado 5 - 9 ", Variables.Globales.FormasMensajes.BarraEstado)

                    TipoAux = [Enum].GetName(GetType(TiposDoc), eTipoDoc).ToString

                    Funciones.Genericas.MostrarMensaje("Generando Timbrado 5 - 10 ", Variables.Globales.FormasMensajes.BarraEstado)

                    sQuery.Value = sQuery.Value.Replace("@1", CStr(iDocEntryDocumento))

                    Funciones.Genericas.MostrarMensaje("Generando Timbrado 5 - 11 -  " + sQuery.Value, Variables.Globales.FormasMensajes.BarraEstado)

                    sboConsultaHeader = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                    sboConsultaHeader.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    Funciones.Genericas.MostrarMensaje("Generando Timbrado 5 - 12 ", Variables.Globales.FormasMensajes.BarraEstado)

                    If sboConsultaHeader.RecordCount = 0 Then
                        Throw New Exception("No se lograron obtener los datos de cabecera, contacte a desarrollo")
                    End If

                    Funciones.Genericas.MostrarMensaje("Generando Timbrado 5 - 13 ", Variables.Globales.FormasMensajes.BarraEstado)

                    sSerie = sboConsultaHeader.Fields.Item("Serie").Value.ToString.Trim


                    Funciones.Genericas.MostrarMensaje("Generando Timbrado 11 ", Variables.Globales.FormasMensajes.BarraEstado)

                    sRutaTemp = String.Format("{0}\Temp_{1}{2}", sRutaSAP, [Enum].GetName(GetType(TiposDoc), eTipoDoc), CStr(iDocEntryDocumento))

                    'sNombreXMLTemp = String.Format("{0}_E{1}_N{2}.xml", [Enum].GetName(GetType(TiposDoc), eTipoDoc), CStr(iDocEntryDocumento), CStr(iDocNumDocumento))

                    'sNombreXMLTimbrado = String.Format("{0}_E{1}_N{2}_T.xml", [Enum].GetName(GetType(TiposDoc), eTipoDoc), CStr(iDocEntryDocumento), CStr(iDocNumDocumento))

                    'sNombreXMLAddenda = String.Format("{0}_E{1}_N{2}_T.xml", [Enum].GetName(GetType(TiposDoc), eTipoDoc), CStr(iDocEntryDocumento), CStr(iDocNumDocumento))

                    Funciones.Genericas.MostrarMensaje("Generando Timbrado 12 ", Variables.Globales.FormasMensajes.BarraEstado)

                    sNombreXMLTemp = String.Format("{0}-{1}-{2}.xml", TaxIdNum, sSerie, CStr(iDocNumDocumento))

                    Funciones.Genericas.MostrarMensaje("Generando Timbrado 13 ", Variables.Globales.FormasMensajes.BarraEstado)

                    sNombreXMLTimbrado = String.Format("{0}-{1}-{2}.xml", TaxIdNum, [Enum].GetName(GetType(TiposDoc), eTipoDoc).ToString + "-" + sSerie, CStr(iDocNumDocumento))

                    Funciones.Genericas.MostrarMensaje("Generando Timbrado 14 ", Variables.Globales.FormasMensajes.BarraEstado)

                    sNombreXMLAddenda = String.Format("{0}-{1}-{2}.xml", TaxIdNum, [Enum].GetName(GetType(TiposDoc), eTipoDoc).ToString + "-" + sSerie, CStr(iDocNumDocumento))

                    Funciones.Genericas.MostrarMensaje("Generando Timbrado 15 ", Variables.Globales.FormasMensajes.BarraEstado)

                    sDocEntryDoc = CStr(iDocNumDocumento)

                    sPAC = sPACTimbrado

                    sModo = sModoTimbrado
                End If

                Funciones.Genericas.MostrarMensaje("Generando Timbrado 16 ", Variables.Globales.FormasMensajes.BarraEstado)

                If Not Directory.Exists(sRutaTemp) Then
                    Directory.CreateDirectory(sRutaTemp)
                End If

                sDirectorioTemp = String.Format("{0}\{1}", sRutaTemp, sNombreXMLTemp)

                sRutaTimbrado = String.Format("{0}\SAT\{1}\{2}\{3}", sRutaSAP, Date.Now.Year.ToString, Date.Now.Month.ToString, Date.Now.Day.ToString)

                sRutaAddenda = String.Format("{0}\SAT\{1}\{2}\{3}\Addenda", sRutaSAP, Date.Now.Year.ToString, Date.Now.Month.ToString, Date.Now.Day.ToString)

                sDirectorioTimbrado = String.Format("{0}\{1}", sRutaTimbrado, sNombreXMLTimbrado)
                sDirectorioAddenda = String.Format("{0}\{1}", sRutaAddenda, sNombreXMLAddenda)

                Funciones.Genericas.MostrarMensaje("Generando sDirectorioTemp - " + sDirectorioTemp, Variables.Globales.FormasMensajes.BarraEstado)
                Funciones.Genericas.MostrarMensaje("Generando sRutaTimbrado - " + sRutaTimbrado, Variables.Globales.FormasMensajes.BarraEstado)
                Funciones.Genericas.MostrarMensaje("Generando sDirectorioTimbrado - " + sDirectorioTimbrado, Variables.Globales.FormasMensajes.BarraEstado)

                If Not Directory.Exists(sRutaTimbrado) Then
                    Directory.CreateDirectory(sRutaTimbrado)
                End If

                Dim Ban As Boolean = True

                If Not VerificarTimbrado(iDocEntryDocumento, sDirectorioTemp, sDirectorioTimbrado, TipoAux) Then
                    Ban = False
                    'Return False
                End If
                If Ban = True Then
                    'Generamos XML
                    If Not GenerarXML(sDirectorioTemp, bVentanaCargada, sFormaUID, sTipoDoc, xmlDocumento, sError) Then
                        Return False
                    End If

                    Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal - 1", Variables.Globales.FormasMensajes.BarraEstado)

                    'Generamos cadena original
                    If Not GenerarCadenaOriginal(xmlDocumento, sRutaTemp, sDirectorioTemp, sError) Then
                        Return False
                    End If

                    Funciones.Genericas.MostrarMensaje("Generando TimbrarDocumento - 1", Variables.Globales.FormasMensajes.BarraEstado)

                    'Mandamos timbrar con el PAC
                    If Not TimbrarDocumento(sPAC, sModo, xmlDocumento, sDirectorioTemp, sDirectorioTimbrado, sError) Then
                        Return False
                    End If

                    'Eliminamos carpeta temporal
                    If Directory.Exists(sRutaTemp) Then
                        Directory.Delete(sRutaTemp, True)
                    End If

                    Funciones.Genericas.MostrarMensaje("ActualizaDatosTimbradoCFDI - 1", Variables.Globales.FormasMensajes.BarraEstado)

                    'Actualizamos datos en UDO de CFDI
                    If Not ActualizaDatosTimbradoCFDI(sDirectorioTimbrado, sNombreXMLTimbrado, bVentanaCargada, sFormaUID, sError) Then
                        Return False
                    End If

                    Funciones.Genericas.MostrarMensaje("ActualizarDocumentoOrigen - 1", Variables.Globales.FormasMensajes.BarraEstado)

                    'Actualizamos datos en documento origen
                    If Not ActualizarDocumentoOrigen(bVentanaCargada, sFormaUID, sError) Then
                        Return False
                    End If

                    If Not Directory.Exists(sRutaAddenda) Then
                        Directory.CreateDirectory(sRutaAddenda)
                    End If

                    Funciones.Genericas.MostrarMensaje("GenerarAddenda - 1", Variables.Globales.FormasMensajes.BarraEstado)

                    If Not GenerarAddenda(sDirectorioTimbrado, sDirectorioAddenda, sError, bVentanaCargada, sFormaUID, sRutaAddenda, sTipoDoc) Then
                        Return False
                    End If



                    sNombrePDF = sNombreXMLTimbrado.Replace(".xml", ".pdf")

                    Funciones.Genericas.MostrarMensaje("Generando 2 RutaRPT 2 " + RutaRPT, Variables.Globales.FormasMensajes.BarraEstado)
                    Funciones.Genericas.MostrarMensaje("Generando 2 sNombreArchivo 2 " + sRutaTimbrado, Variables.Globales.FormasMensajes.BarraEstado)
                    Funciones.Genericas.MostrarMensaje("Generando 2 sRutaArchivo 2 " + sNombrePDF, Variables.Globales.FormasMensajes.BarraEstado)

                    sRutaTimbrado = sRutaTimbrado + "\" + sNombrePDF

                    Funciones.Genericas.MostrarMensaje("GeneraPDF - 1", Variables.Globales.FormasMensajes.BarraEstado)

                    'Generamos el PDF
                    If GeneraPDF(RutaRPT, sRutaTimbrado, sNombrePDF, bVentanaCargada, sFormaUID, sError) Then
                        'Actualizamos Registro de PDF en UDO de CFDI
                        If Not AgregaRegistroPDF(sRutaTimbrado, sNombrePDF, bVentanaCargada, sFormaUID, sError) Then
                            Funciones.Genericas.MostrarMensaje(String.Format("No se pudo guardar el registro del PDF: {0}", sError), Variables.Globales.FormasMensajes.BarraEstado, BoStatusBarMessageType.smt_Error)
                        End If
                    Else
                        Funciones.Genericas.MostrarMensaje(String.Format("No se pudo generar el PDF: {0}", sError), Variables.Globales.FormasMensajes.BarraEstado, BoStatusBarMessageType.smt_Error)
                    End If

                    'Mandamos correo
                    fSendMail(sDocEntryDoc, sTipoDoc)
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
                Funciones.Genericas.LiberaObjeto(sboForma)
            End Try
        End Function


        Private Function VerificarTimbrado(ByVal iDocEntryDocumento As Integer, ByVal sDirectorioTemp As String, ByVal sDirectorioTimbrado As String, ByVal sTipo As String) As Boolean

            Dim sboRevisarTimbrado As Recordset = Nothing
            Dim sboRevisarError As Recordset = Nothing
            Dim sboDoc As Documents = Nothing
            Dim sboPago As Payments = Nothing
            Dim sQuery As String

            Dim BanAux As Boolean = True

            Funciones.Genericas.MostrarMensaje("VerificarTimbrado - ", Variables.Globales.FormasMensajes.BarraEstado)
            Funciones.Genericas.MostrarMensaje("iDocEntryDocumento - " + iDocEntryDocumento.ToString, Variables.Globales.FormasMensajes.BarraEstado)
            Funciones.Genericas.MostrarMensaje("sDirectorioTemp - " + sDirectorioTemp, Variables.Globales.FormasMensajes.BarraEstado)
            Funciones.Genericas.MostrarMensaje("sDirectorioTimbrado - " + sDirectorioTimbrado, Variables.Globales.FormasMensajes.BarraEstado)
            Funciones.Genericas.MostrarMensaje("sTipo - " + sTipo, Variables.Globales.FormasMensajes.BarraEstado)

            'If File.Exists(sDirectorioTemp) Then
            '    BanAux = False
            '    Funciones.Genericas.MostrarMensaje("Ya existe el archivo - " + sDirectorioTemp, Variables.Globales.FormasMensajes.BarraEstado)
            '    Funciones.Genericas.MostrarMensaje("Ya existe un proceso de timbrado del documento 1", Variables.Globales.FormasMensajes.BarraEstado)
            '    'Return False
            'End If

            If File.Exists(sDirectorioTimbrado) Then
                BanAux = False
                Funciones.Genericas.MostrarMensaje("Ya existe el archivo - " + sDirectorioTimbrado, Variables.Globales.FormasMensajes.BarraEstado)
                Funciones.Genericas.MostrarMensaje("Ya existe un proceso de timbrado del documento 2", Variables.Globales.FormasMensajes.BarraEstado)
                'Return False
            End If



            Select Case Variables.Globales.DI_API.DbServerType
                Case BoDataServerTypes.dst_HANADB
                    Funciones.Genericas.MostrarMensaje("Generando Timbrado 1 - 2 ", Variables.Globales.FormasMensajes.BarraEstado)
                    sQuery = Funciones.Genericas.LeerEmbebido("BXP_Hana_RevisarTimbrado.sql")
                Case Else
                    Funciones.Genericas.MostrarMensaje("Generando Timbrado 1 - 3 ", Variables.Globales.FormasMensajes.BarraEstado)
                    sQuery = String.Empty   'Agregar consulta SQL
            End Select

            sQuery = sQuery.Replace("@1", CStr(iDocEntryDocumento))
            sQuery = sQuery.Replace("@2", CStr(sTipo))

            Funciones.Genericas.MostrarMensaje("sQuery - " + sQuery, Variables.Globales.FormasMensajes.BarraEstado)

            sboRevisarTimbrado = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
            sboRevisarTimbrado.DoQuery(sQuery)

            sboRevisarTimbrado.MoveFirst()

            If sboRevisarTimbrado.RecordCount > 0 Then
                Funciones.Genericas.MostrarMensaje("Ya existe un registro timbrado - " + sDirectorioTimbrado, Variables.Globales.FormasMensajes.BarraEstado)

                BanAux = False

            End If

            If BanAux = False Then

                Funciones.Genericas.MostrarMensaje("Pausa ", Variables.Globales.FormasMensajes.BarraEstado)

                System.Threading.Thread.Sleep(10000)

                Funciones.Genericas.MostrarMensaje("Fin de la Pausa ", Variables.Globales.FormasMensajes.BarraEstado)

                Funciones.Genericas.MostrarMensaje("Ya existe un proceso de timbrado del documento ", Variables.Globales.FormasMensajes.BarraEstado)

                If sboRevisarTimbrado.RecordCount > 0 Then
                    Select Case sTipo
                        Case "FD"
                            sboDoc = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.oInvoices)
                        Case "NC"
                            sboDoc = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.oCreditNotes)
                        Case "PG"
                            sboPago = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.oIncomingPayments)
                        Case "CP"
                            sboDoc = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.oDeliveryNotes)
                        Case "SA"
                            sboDoc = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.oInventoryGenExit)
                        Case Else
                            'sError = "Documento origen no soportado, contacte a desarrollo"

                            'oConexion.Sbo_DI.EndTransaction(BoWfTransOpt.wf_RollBack)

                            Return False
                    End Select

                    Select Case sTipo
                        Case "FD", "NC", "CP"
                            Funciones.Genericas.MostrarMensaje("Actualizando FD, NC, CP ", Variables.Globales.FormasMensajes.BarraEstado)
                            If Not sboDoc.GetByKey(iDocEntryDocumento) Then
                                'sError = "Error al recuperar el documento origen para sincronizar registros, contacte a desarrollo"
                                Return False
                            End If

                            Funciones.Genericas.MostrarMensaje("Documento localizado ", Variables.Globales.FormasMensajes.BarraEstado)
                            Funciones.Genericas.MostrarMensaje("Documento localizado " + sboRevisarTimbrado.Fields.Item("DocEntry").Value.ToString, Variables.Globales.FormasMensajes.BarraEstado)

                            sboDoc.UserFields.Fields.Item("U_BXP_INM_DETM").Value = sboRevisarTimbrado.Fields.Item("DocEntry").Value.ToString

                            If sboDoc.Update <> 0 Then
                                Throw New Exception(String.Format("{0} - {1}", Variables.Globales.DI_API.GetLastErrorCode, Variables.Globales.DI_API.GetLastErrorDescription))
                            End If

                        Case "PG"
                            Funciones.Genericas.MostrarMensaje("Actualizando Pagos ", Variables.Globales.FormasMensajes.BarraEstado)
                            If Not sboPago.GetByKey(iDocEntryDocumento) Then
                                'sError = "Error al recuperar el documento origen para sincronizar registros, contacte a desarrollo"
                                Return False
                            End If

                            Funciones.Genericas.MostrarMensaje("Documento localizado ", Variables.Globales.FormasMensajes.BarraEstado)
                            Funciones.Genericas.MostrarMensaje("Documento localizado " + sboRevisarTimbrado.Fields.Item("DocEntry").Value.ToString, Variables.Globales.FormasMensajes.BarraEstado)

                            sboPago.UserFields.Fields.Item("U_BXP_INM_DETM").Value = sboRevisarTimbrado.Fields.Item("DocEntry").Value.ToString

                            If sboPago.Update <> 0 Then
                                Throw New Exception(String.Format("{0} - {1}", Variables.Globales.DI_API.GetLastErrorCode, Variables.Globales.DI_API.GetLastErrorDescription))
                            End If

                    End Select

                Else

                    Select Case Variables.Globales.DI_API.DbServerType
                        Case BoDataServerTypes.dst_HANADB
                            Funciones.Genericas.MostrarMensaje("Generando Timbrado 1 - 2 ", Variables.Globales.FormasMensajes.BarraEstado)
                            sQuery = Funciones.Genericas.LeerEmbebido("BXP_Hana_RevisarError.sql")
                        Case Else
                            Funciones.Genericas.MostrarMensaje("Generando Timbrado 1 - 3 ", Variables.Globales.FormasMensajes.BarraEstado)
                            sQuery = String.Empty   'Agregar consulta SQL
                    End Select

                    sQuery = sQuery.Replace("@1", CStr(iDocEntryDocumento))
                    sQuery = sQuery.Replace("@2", CStr(sTipo))

                    Funciones.Genericas.MostrarMensaje("sQuery - " + sQuery, Variables.Globales.FormasMensajes.BarraEstado)

                    sboRevisarError = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboRevisarError.DoQuery(sQuery)

                    sboRevisarError.MoveFirst()

                    If sboRevisarError.RecordCount > 0 Then
                        Select Case sTipo
                            Case "FD"
                                sboDoc = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.oInvoices)
                            Case "NC"
                                sboDoc = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.oCreditNotes)
                            Case "PG"
                                sboPago = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.oIncomingPayments)
                            Case "CP"
                                sboDoc = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.oDeliveryNotes)
                            Case "SA"
                                sboDoc = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.oInventoryGenExit)
                            Case Else
                                'sError = "Documento origen no soportado, contacte a desarrollo"

                                'oConexion.Sbo_DI.EndTransaction(BoWfTransOpt.wf_RollBack)

                                Return False
                        End Select

                        Select Case sTipo
                            Case "FD", "NC", "CP"
                                Funciones.Genericas.MostrarMensaje("Actualizando FD, NC, CP ", Variables.Globales.FormasMensajes.BarraEstado)
                                If Not sboDoc.GetByKey(iDocEntryDocumento) Then
                                    'sError = "Error al recuperar el documento origen para sincronizar registros, contacte a desarrollo"
                                    Return False
                                End If

                                Funciones.Genericas.MostrarMensaje("Documento localizado ", Variables.Globales.FormasMensajes.BarraEstado)
                                Funciones.Genericas.MostrarMensaje("Documento localizado " + sboRevisarError.Fields.Item("DocEntry").Value.ToString, Variables.Globales.FormasMensajes.BarraEstado)

                                sboDoc.UserFields.Fields.Item("U_BXP_INM_DETM").Value = sboRevisarError.Fields.Item("DocEntry").Value.ToString

                                If sboDoc.Update <> 0 Then
                                    Throw New Exception(String.Format("{0} - {1}", Variables.Globales.DI_API.GetLastErrorCode, Variables.Globales.DI_API.GetLastErrorDescription))
                                End If

                            Case "PG"
                                Funciones.Genericas.MostrarMensaje("Actualizando Pagos ", Variables.Globales.FormasMensajes.BarraEstado)
                                If Not sboPago.GetByKey(iDocEntryDocumento) Then
                                    'sError = "Error al recuperar el documento origen para sincronizar registros, contacte a desarrollo"
                                    Return False
                                End If

                                Funciones.Genericas.MostrarMensaje("Documento localizado ", Variables.Globales.FormasMensajes.BarraEstado)
                                Funciones.Genericas.MostrarMensaje("Documento localizado " + sboRevisarError.Fields.Item("DocEntry").Value.ToString, Variables.Globales.FormasMensajes.BarraEstado)

                                sboPago.UserFields.Fields.Item("U_BXP_INM_DETM").Value = sboRevisarError.Fields.Item("DocEntry").Value.ToString

                                If sboPago.Update <> 0 Then
                                    Throw New Exception(String.Format("{0} - {1}", Variables.Globales.DI_API.GetLastErrorCode, Variables.Globales.DI_API.GetLastErrorDescription))
                                End If

                        End Select
                    End If

                End If



                Return False
            End If

            Return True
        End Function

        Public Function ProcesarAddenda(ByVal bVentanaCargada As Boolean, ByVal sFormaUID As String, ByRef sError As String) As Boolean

            Dim sNombreXMLTemp As String
            Dim sNombreXMLTimbrado As String
            Dim sNombreXMLAddenda As String
            Dim sRutaSAP As String
            Dim sRutaTemp As String
            Dim sRutaTimbrado As String
            Dim sRutaAddenda As String
            Dim sDirectorioTemp As String
            Dim sDirectorioTimbrado As String
            Dim sDirectorioAddenda As String
            Dim sPAC As String
            Dim sModo As String
            Dim xmlDocumento As XmlDocument = Nothing
            Dim sboForma As Form = Nothing

            Dim Folio As String

            Dim FechaTimbrado As Date

            Dim sDocEntryDoc As String = ""
            Dim sTipoDoc As String = ""

            Try
                'Comprobación y creación de carpetas
                sRutaSAP = Funciones.Genericas.ObtenerDirectorioAccesoSAP(Variables.Globales.ViasAcceso.XML, sError)

                Dim Tipo As String

                If sRutaSAP = "E" Then
                    Return False
                End If

                If sRutaSAP = String.Empty Then
                    sError = "La vía de acceso a XMLs no esta configurada, configurela en el menú de parametrizaciones generales"

                    Return False
                End If

                If sRutaSAP.EndsWith("\") Then
                    sRutaSAP = sRutaSAP.Substring(0, sRutaSAP.Length - 1)
                End If

                Dim sboConsultaTaxIdNum As Recordset = Nothing

                Dim sQuery As SupportLayer.ST.ConsultaSQL

                sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerTaxIdNum.sql")

                sboConsultaTaxIdNum = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                sboConsultaTaxIdNum.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                sboConsultaTaxIdNum.MoveFirst()

                Dim TaxIdNum As String = sboConsultaTaxIdNum.Fields.Item("TaxIdNum").Value.ToString.Trim

                If bVentanaCargada Then
                    'Recuperamos el form
                    sboForma = Variables.Globales.UI_API.Forms.Item(sFormaUID)

                    Tipo = CType(sboForma.Items.Item("etTipOrig").Specific, EditText).Value.Trim

                    Folio = CType(sboForma.Items.Item("etIdTimb").Specific, EditText).Value.Trim

                    sRutaTemp = String.Format("{0}\Temp_{1}{2}", sRutaSAP, CType(sboForma.Items.Item("etTipOrig").Specific, EditText).Value.Trim, CType(sboForma.Items.Item("etDcEntOrg").Specific, EditText).Value.Trim)

                    sNombreXMLTemp = String.Format("{0}-{1}-{2}.xml", TaxIdNum, CType(sboForma.Items.Item("etSerieDoc").Specific, EditText).Value.Trim, CType(sboForma.Items.Item("etFolioDoc").Specific, EditText).Value.Trim)

                    sNombreXMLTimbrado = String.Format("{0}-{1}-{2}.xml", TaxIdNum, Tipo + "-" + CType(sboForma.Items.Item("etSerieDoc").Specific, EditText).Value.Trim, CType(sboForma.Items.Item("etFolioDoc").Specific, EditText).Value.Trim)

                    sNombreXMLAddenda = String.Format("{0}-{1}-{2}.xml", TaxIdNum, Tipo + "-" + CType(sboForma.Items.Item("etSerieDoc").Specific, EditText).Value.Trim, CType(sboForma.Items.Item("etFolioDoc").Specific, EditText).Value.Trim)

                    sDocEntryDoc = CType(sboForma.Items.Item("etFolioDoc").Specific, EditText).Value.Trim

                    'sNombreXMLTemp = String.Format("{0}_E{1}_N{2}.xml", CType(sboForma.Items.Item("etTipOrig").Specific, EditText).Value.Trim, CType(sboForma.Items.Item("etDcEntOrg").Specific, EditText).Value.Trim, CType(sboForma.Items.Item("etFolioDoc").Specific, EditText).Value.Trim)

                    'sNombreXMLTimbrado = String.Format("{0}_E{1}_N{2}_T.xml", CType(sboForma.Items.Item("etTipOrig").Specific, EditText).Value.Trim, CType(sboForma.Items.Item("etDcEntOrg").Specific, EditText).Value.Trim, CType(sboForma.Items.Item("etFolioDoc").Specific, EditText).Value.Trim)

                    'sNombreXMLAddenda = String.Format("{0}_E{1}_N{2}_T_A.xml", CType(sboForma.Items.Item("etTipOrig").Specific, EditText).Value.Trim, CType(sboForma.Items.Item("etDcEntOrg").Specific, EditText).Value.Trim, CType(sboForma.Items.Item("etFolioDoc").Specific, EditText).Value.Trim)

                    sPAC = CType(sboForma.Items.Item("etPACTimb").Specific, EditText).Value.Trim

                    sModo = CType(sboForma.Items.Item("cbModo").Specific, ComboBox).Selected.Value.Trim

                    If Tipo = "FD" Then
                        sTipoDoc = "INV"
                    ElseIf Tipo = "NC" Then
                        sTipoDoc = "RIN"
                    ElseIf Tipo = "CP" Then
                        sTipoDoc = "DLN"
                    ElseIf Tipo = "TS" Then
                        sTipoDoc = "WTR"
                    ElseIf Tipo = "SA" Then
                        sTipoDoc = "IGE"
                    ElseIf Tipo = "PG" Then
                        sTipoDoc = "RCT"
                    End If

                    Funciones.Genericas.LiberaObjeto(sboForma)

                    Funciones.Genericas.MostrarMensaje("Generando 1 ", Variables.Globales.FormasMensajes.BarraEstado)

                    Dim sboConsultaAddenda As Recordset = Nothing

                    'Dim sQuery As String

                    sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_FechaTim.sql")

                    Funciones.Genericas.MostrarMensaje("Generando 1 - 01 ", Variables.Globales.FormasMensajes.BarraEstado)



                    Funciones.Genericas.MostrarMensaje("Generando 1 - 02 ", Variables.Globales.FormasMensajes.BarraEstado)

                    Funciones.Genericas.MostrarMensaje("sQuery " + sQuery.Value, Variables.Globales.FormasMensajes.BarraEstado)

                    Funciones.Genericas.MostrarMensaje("Generando 1 - 1 ", Variables.Globales.FormasMensajes.BarraEstado)

                    sQuery.Value = sQuery.Value.Replace("@1", Folio)

                    Funciones.Genericas.MostrarMensaje("Generando 1 - 2 ", Variables.Globales.FormasMensajes.BarraEstado)

                    sboConsultaAddenda = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    Funciones.Genericas.MostrarMensaje("Generando 1 - 3 ", Variables.Globales.FormasMensajes.BarraEstado)

                    sboConsultaAddenda.MoveFirst()

                    Funciones.Genericas.MostrarMensaje("Generando 1 - 4 ", Variables.Globales.FormasMensajes.BarraEstado)

                    'Dim DocEntryDocAct As String = sboConsultaAddenda.Fields.Item("DocEntry").Value.ToString.Trim

                    'Funciones.Genericas.MostrarMensaje("Generando Fecha - " + CType(sboForma.Items.Item("etFechaTim").Specific, StaticText).Value.Trim, Variables.Globales.FormasMensajes.BarraEstado)

                    'etFechaTim

                    Funciones.Genericas.MostrarMensaje("Generando Fecha - " + sboConsultaAddenda.Fields.Item("U_BXP_INM_FCHT").Value.ToString.Trim(), Variables.Globales.FormasMensajes.BarraEstado)

                    Funciones.Genericas.MostrarMensaje("Generando 1 - 5 ", Variables.Globales.FormasMensajes.BarraEstado)


                    FechaTimbrado = sboConsultaAddenda.Fields.Item("U_BXP_INM_FCHT").Value

                    Funciones.Genericas.MostrarMensaje("Generando 1 - 6 ", Variables.Globales.FormasMensajes.BarraEstado)

                    Funciones.Genericas.MostrarMensaje("Generando 2 ", Variables.Globales.FormasMensajes.BarraEstado)




                Else
                    sRutaTemp = String.Format("{0}\Temp_{1}{2}", sRutaSAP, [Enum].GetName(GetType(TiposDoc), eTipoDoc), CStr(iDocEntryDocumento))

                    sNombreXMLTemp = String.Format("{0}-{1}-{2}.xml", TaxIdNum, sSerie, CStr(iDocNumDocumento))

                    sNombreXMLTimbrado = String.Format("{0}-{1}-{2}.xml", TaxIdNum, [Enum].GetName(GetType(TiposDoc), eTipoDoc).ToString + "-" + sSerie, CStr(iDocNumDocumento))

                    sNombreXMLAddenda = String.Format("{0}-{1}-{2}.xml", TaxIdNum, sSerie, CStr(iDocNumDocumento))

                    sDocEntryDoc = CStr(iDocNumDocumento)


                    If [Enum].GetName(GetType(TiposDoc), eTipoDoc).ToString = "FD" Then
                        sTipoDoc = "INV"
                    ElseIf [Enum].GetName(GetType(TiposDoc), eTipoDoc).ToString = "FA" Then
                        sTipoDoc = "DPI"
                    ElseIf [Enum].GetName(GetType(TiposDoc), eTipoDoc).ToString = "CP" Then
                        sTipoDoc = "DLN"
                    ElseIf [Enum].GetName(GetType(TiposDoc), eTipoDoc).ToString = "TS" Then
                        sTipoDoc = "WTR"
                    ElseIf [Enum].GetName(GetType(TiposDoc), eTipoDoc).ToString = "SA" Then
                        sTipoDoc = "IGE"
                    ElseIf [Enum].GetName(GetType(TiposDoc), eTipoDoc).ToString = "NC" Then
                        sTipoDoc = "RIN"
                    ElseIf [Enum].GetName(GetType(TiposDoc), eTipoDoc).ToString = "PG" Then
                        sTipoDoc = "RCT"
                    End If

                    'sNombreXMLTemp = String.Format("{0}_E{1}_N{2}.xml", [Enum].GetName(GetType(TiposDoc), eTipoDoc), CStr(iDocEntryDocumento), CStr(iDocNumDocumento))

                    'sNombreXMLTimbrado = String.Format("{0}_E{1}_N{2}_T.xml", [Enum].GetName(GetType(TiposDoc), eTipoDoc), CStr(iDocEntryDocumento), CStr(iDocNumDocumento))

                    'sNombreXMLAddenda = String.Format("{0}_E{1}_N{2}_T_A.xml", [Enum].GetName(GetType(TiposDoc), eTipoDoc), CStr(iDocEntryDocumento), CStr(iDocNumDocumento))

                    sPAC = sPACTimbrado

                    sModo = sModoTimbrado

                    FechaTimbrado = Now.ToShortDateString
                End If

                If Not Directory.Exists(sRutaTemp) Then
                    Directory.CreateDirectory(sRutaTemp)
                End If

                sDirectorioTemp = String.Format("{0}\{1}", sRutaTemp, sNombreXMLTemp)

                sRutaTimbrado = String.Format("{0}\SAT\{1}\{2}\{3}", sRutaSAP, FechaTimbrado.Year.ToString, FechaTimbrado.Month.ToString, FechaTimbrado.Day.ToString)

                sRutaAddenda = String.Format("{0}\SAT\{1}\{2}\{3}\Addenda", sRutaSAP, FechaTimbrado.Year.ToString, FechaTimbrado.Month.ToString, FechaTimbrado.Day.ToString)

                sDirectorioTimbrado = String.Format("{0}\{1}", sRutaTimbrado, sNombreXMLTimbrado)
                sDirectorioAddenda = String.Format("{0}\{1}", sRutaAddenda, sNombreXMLAddenda)

                Funciones.Genericas.MostrarMensaje("Generando sDirectorioTemp - " + sDirectorioTemp, Variables.Globales.FormasMensajes.BarraEstado)
                Funciones.Genericas.MostrarMensaje("Generando sRutaTimbrado - " + sRutaTimbrado, Variables.Globales.FormasMensajes.BarraEstado)
                Funciones.Genericas.MostrarMensaje("Generando sDirectorioTimbrado - " + sDirectorioTimbrado, Variables.Globales.FormasMensajes.BarraEstado)

                Funciones.Genericas.MostrarMensaje("Generando sRutaAddenda - " + sRutaAddenda, Variables.Globales.FormasMensajes.BarraEstado)

                If Not Directory.Exists(sRutaTimbrado) Then
                    Directory.CreateDirectory(sRutaTimbrado)
                End If

                If Not Directory.Exists(sRutaAddenda) Then
                    Directory.CreateDirectory(sRutaAddenda)
                End If

                If Not GenerarAddenda(sDirectorioTimbrado, sDirectorioAddenda, sError, bVentanaCargada, sFormaUID, sRutaAddenda, sTipoDoc) Then
                    Return False
                End If

                fSendMail(sDocEntryDoc, sTipoDoc)

                Funciones.Genericas.MostrarMensaje("Genero Addenda - " + sDirectorioAddenda, Variables.Globales.FormasMensajes.BarraEstado)

                Return True
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                Return False
            Finally
                Funciones.Genericas.LiberaObjeto(sboForma)
            End Try
        End Function

        Public Function ProcesarVerificar(ByVal bVentanaCargada As Boolean, ByVal sFormaUID As String, ByRef sError As String) As Boolean

            Dim sModo As String
            Dim sboForma As Form = Nothing

            Dim UUID As String = ""
            Dim RfcE As String = ""
            Dim RfcR As String = ""
            Dim Total As Double = 0

            Try
                sboForma = Variables.Globales.UI_API.Forms.Item(sFormaUID)
                sModo = CType(sboForma.Items.Item("cbModo").Specific, ComboBox).Selected.Value.Trim
                UUID = CType(sboForma.Items.Item("etUUID").Specific, EditText).Value.Trim
                RfcE = CType(sboForma.Items.Item("etRFCEm").Specific, EditText).Value.Trim
                RfcR = CType(sboForma.Items.Item("etRFCRe").Specific, EditText).Value.Trim
                Total = CDbl(CType(sboForma.Items.Item("etTotal").Specific, EditText).Value.Trim)

                'Mandamos timbrar con el PAC
                If Not VerificarEDICOM(sModo, UUID, RfcE, RfcR, Total) Then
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
                Funciones.Genericas.LiberaObjeto(sboForma)
            End Try
        End Function

        Private sCancelStatus As String
        Private sIsCancelable As String
        Private sStatus As String
        Private sUuidToCancel As String

        Dim EDIWebService As TimbraEDICOMCFDi32.CFDiService
        Dim cancellationResponse As TimbraEDICOMCFDi32.CancelData

        Private sSourceXMLPath As String
        Private xSourceXML As XmlDocument
        Private sTargetXMLPath As String

        Private sResultMessage As String

        Public Function ProcesarCancelar(ByVal bVentanaCargada As Boolean, ByVal sFormaUID As String, ByRef sError As String) As Boolean

            Dim msXML As MemoryStream = Nothing
            Dim writer As XmlTextWriter = Nothing
            Dim UTF8withoutBOM As Encoding = Nothing

            Dim enc As Encoding = Nothing
            Dim ackXmlDoc As XmlDocument = Nothing
            Dim ackElement As XmlNode = Nothing
            Dim ackElementFrmted As XmlElement = Nothing
            Dim ackAttr As XmlAttribute = Nothing
            Dim dclaration As XmlDeclaration = Nothing

            Dim docBytes As Byte() = Nothing

            Dim fleBytes As Byte() = Nothing

            Dim sModo As String
            Dim sboForma As Form = Nothing

            Dim UUID As String = ""
            Dim RfcE As String = ""
            Dim RfcR As String = ""
            Dim Total As Double = 0

            Dim itmCounter As Integer = 0
            Dim ackString As String = ""

            Dim sQuery As SupportLayer.ST.ConsultaSQL
            Dim sUsuarioPAC As String
            Dim sPasswordPAC As String
            Dim sboConsulta As Recordset = Nothing
            Dim pCsdPass As String
            Dim sRutaSAP As String
            Dim sRutaCANCELACIONES As String
            Dim FechaTimbrado As Date
            Dim Folio As String

            Dim FolioDocEntry As String
            Dim Tipo As String

            Dim sDirectorioCANCELACIONES As String

            Try


                sboForma = Variables.Globales.UI_API.Forms.Item(sFormaUID)

                Folio = CType(sboForma.Items.Item("etIdTimb").Specific, EditText).Value.Trim

                sModo = CType(sboForma.Items.Item("cbModo").Specific, ComboBox).Selected.Value.Trim

                UUID = CType(sboForma.Items.Item("etUUID").Specific, EditText).Value.Trim

                RfcE = CType(sboForma.Items.Item("etRFCEm").Specific, EditText).Value.Trim

                RfcR = CType(sboForma.Items.Item("etRFCRe").Specific, EditText).Value.Trim

                Total = CDbl(CType(sboForma.Items.Item("etTotal").Specific, EditText).Value.Trim)

                FolioDocEntry = CType(sboForma.Items.Item("etDcEntOrg").Specific, EditText).Value.Trim

                Tipo = CType(sboForma.Items.Item("etTipOrig").Specific, EditText).Value.Trim

                If VerificarEDICOM(sModo, UUID, RfcE, RfcR, Total) Then

                    ackXmlDoc = New XmlDocument

                    sRutaSAP = Funciones.Genericas.ObtenerDirectorioAccesoSAP(Variables.Globales.ViasAcceso.XML, sError)

                    If sRutaSAP = "E" Then
                        Return False
                    End If

                    If sRutaSAP = String.Empty Then
                        sError = "La vía de acceso a XMLs no esta configurada, configurela en el menú de parametrizaciones generales"

                        Return False
                    End If

                    If sRutaSAP.EndsWith("\") Then
                        sRutaSAP = sRutaSAP.Substring(0, sRutaSAP.Length - 1)
                    End If

                    Dim sboConsultaAddenda As Recordset = Nothing

                    'Dim sQuery As String

                    sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_FechaTim.sql")

                    sQuery.Value = sQuery.Value.Replace("@1", Folio)

                    sboConsultaAddenda = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    sboConsultaAddenda.MoveFirst()

                    FechaTimbrado = sboConsultaAddenda.Fields.Item("U_BXP_INM_FCHT").Value

                    sRutaCANCELACIONES = String.Format("{0}\SAT\{1}\{2}\{3}\CLS", sRutaSAP, FechaTimbrado.Year.ToString, FechaTimbrado.Month.ToString, FechaTimbrado.Day.ToString)

                    If Not Directory.Exists(sRutaCANCELACIONES) Then
                        Directory.CreateDirectory(sRutaCANCELACIONES)
                    End If



                    Dim sNombreXMLCancelacion As String = ""

                    sNombreXMLCancelacion = String.Format("{0}_E{1}_N{2}_T_CLS.xml", CType(sboForma.Items.Item("etTipOrig").Specific, EditText).Value.Trim, CType(sboForma.Items.Item("etDcEntOrg").Specific, EditText).Value.Trim, CType(sboForma.Items.Item("etFolioDoc").Specific, EditText).Value.Trim)

                    sDirectorioCANCELACIONES = String.Format("{0}\{1}", sRutaCANCELACIONES, sNombreXMLCancelacion)

                    Funciones.Genericas.MostrarMensaje("Cancelar 1 " + sDirectorioCANCELACIONES, Variables.Globales.FormasMensajes.BarraEstado)

                    sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCredencialesPAC.sql")

                    sboConsulta = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsulta.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    If sboConsulta.RecordCount = 0 Then
                        Throw New Exception("No se lograron obtener las credenciales del PAC, contacte a desarrollo")
                    End If

                    Funciones.Genericas.MostrarMensaje("Cancelar 01 " + sDirectorioCANCELACIONES, Variables.Globales.FormasMensajes.BarraEstado)

                    sUsuarioPAC = sboConsulta.Fields.Item("USUARIO").Value.ToString.Trim

                    Funciones.Genericas.MostrarMensaje("Cancelar 02 " + sDirectorioCANCELACIONES, Variables.Globales.FormasMensajes.BarraEstado)

                    sPasswordPAC = sboConsulta.Fields.Item("PASSWORD").Value.ToString.Trim

                    Funciones.Genericas.MostrarMensaje("Cancelar 03 " + sDirectorioCANCELACIONES, Variables.Globales.FormasMensajes.BarraEstado)

                    pCsdPass = sboConsulta.Fields.Item("PASSWORDCER").Value.ToString.Trim

                    If sUsuarioPAC = String.Empty Then
                        sError = "No se a configurado el usuario para accesar al PAC, ingresarlo en la ventana de configuraciones del Invoice Manager"

                        Return False
                    End If

                    sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerInfoCertificado.sql")

                    sboConsulta = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsulta.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    If sboConsulta.RecordCount = 0 Then
                        Throw New Exception("No se lograron obtener las credenciales del PAC, contacte a desarrollo")
                    End If

                    Dim pCsdPath As String

                    Funciones.Genericas.MostrarMensaje("Cancelar 04 " + sDirectorioCANCELACIONES, Variables.Globales.FormasMensajes.BarraEstado)

                    pCsdPath = sboConsulta.Fields.Item("CERTIFICADO").Value.ToString.Trim


                    If sPasswordPAC = String.Empty Then
                        sError = "No se a configurado el password para accesar al PAC, ingresarlo en la ventana de configuraciones del Invoice Manager"

                        Return False
                    End If

                    sQuery = Funciones.Genericas.LeerQuery("BXP_MotivoCancelacion.sql")

                    If Tipo = "FD" Then
                        sQuery.Value = sQuery.Value.Replace("@TO", "OINV")
                    ElseIf Tipo = "CP" Then
                        sQuery.Value = sQuery.Value.Replace("@TO", "ODLN")
                    ElseIf Tipo = "TS" Then
                        sQuery.Value = sQuery.Value.Replace("@TO", "OWTR")
                    ElseIf Tipo = "SA" Then
                        sQuery.Value = sQuery.Value.Replace("@TO", "OIGE")
                    ElseIf Tipo = "NC" Then
                        sQuery.Value = sQuery.Value.Replace("@TO", "ORIN")
                    ElseIf Tipo = "PG" Then
                        sQuery.Value = sQuery.Value.Replace("@TO", "ORCT")
                    End If

                    sQuery.Value = sQuery.Value.Replace("@1", FolioDocEntry)

                    sboConsulta = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsulta.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    If sboConsulta.RecordCount = 0 Then
                        Throw New Exception("No se lograron obtener las credenciales del PAC, contacte a desarrollo")
                    End If

                    Dim Motivo As String = ""
                    Dim Sustitucion As String = ""

                    Funciones.Genericas.MostrarMensaje("Cancelar motivo " + sboConsulta.Fields.Item("U_BXP_INM_MCAN").Value.ToString.Trim, Variables.Globales.FormasMensajes.BarraEstado)

                    Motivo = sboConsulta.Fields.Item("U_BXP_INM_MCAN").Value.ToString.Trim

                    Funciones.Genericas.MostrarMensaje("Cancelar sustitucion " + sboConsulta.Fields.Item("U_BXP_INM_SUST").Value.ToString.Trim, Variables.Globales.FormasMensajes.BarraEstado)

                    Sustitucion = sboConsulta.Fields.Item("U_BXP_INM_SUST").Value.ToString.Trim

                    Funciones.Genericas.MostrarMensaje("Cancelar 2 ", Variables.Globales.FormasMensajes.BarraEstado)

                    fleBytes = File.ReadAllBytes(pCsdPath)

                    Funciones.Genericas.MostrarMensaje("Cancelar 3 ", Variables.Globales.FormasMensajes.BarraEstado)

                    EDIWebService = New TimbraEDICOMCFDi32.CFDiService

                    EDIWebService.Timeout = 180000

                    Funciones.Genericas.MostrarMensaje("Cancelar 4 ", Variables.Globales.FormasMensajes.BarraEstado)

                    cancellationResponse = EDIWebService.cancelCFDiAsync(sUsuarioPAC, sPasswordPAC, RfcE, RfcR, UUID, Total, fleBytes, pCsdPass, Motivo, Sustitucion, False)

                    Funciones.Genericas.MostrarMensaje("Cancelar 5 ", Variables.Globales.FormasMensajes.BarraEstado)

                    fleBytes = Convert.FromBase64String(cancellationResponse.ack)

                    Funciones.Genericas.MostrarMensaje("Cancelar 6 ", Variables.Globales.FormasMensajes.BarraEstado)

                    ackString = Encoding.UTF8.GetString(fleBytes)

                    Funciones.Genericas.MostrarMensaje("Cancelar 7 ", Variables.Globales.FormasMensajes.BarraEstado)

                    ackXmlDoc.LoadXml(ackString)

                    Funciones.Genericas.MostrarMensaje("Cancelar 8 ", Variables.Globales.FormasMensajes.BarraEstado)

                    ackElement = ackXmlDoc.GetElementsByTagName("CancelaCFDResult")(0)

                    Funciones.Genericas.MostrarMensaje("Cancelar 9 ", Variables.Globales.FormasMensajes.BarraEstado)

                    If ackElement Is Nothing Then
                        MsgBox("No se encontró el elemento CancelaCFDResult, no se formateará el acuse.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                    End If

                    Funciones.Genericas.MostrarMensaje("Cancelar 10 ", Variables.Globales.FormasMensajes.BarraEstado)

                    xSourceXML = New XmlDocument

                    ackElementFrmted = xSourceXML.CreateElement("Acuse")
                    ackElementFrmted.InnerXml = ackElement.InnerXml

                    ackAttr = xSourceXML.CreateAttribute("xmlns:xsd")
                    ackElementFrmted.Attributes.Append(ackAttr)
                    ackElementFrmted.SetAttribute(ackAttr.Name, "http://www.w3.org/2001/XMLSchema")

                    ackAttr = xSourceXML.CreateAttribute("xmlns:xsi")
                    ackElementFrmted.Attributes.Append(ackAttr)
                    ackElementFrmted.SetAttribute(ackAttr.Name, "http://www.w3.org/2001/XMLSchema-instance")

                    ackAttr = xSourceXML.CreateAttribute("Fecha")
                    ackElementFrmted.Attributes.Append(ackAttr)
                    ackElementFrmted.SetAttribute(ackAttr.Name, ackElement.Attributes("Fecha").Value)

                    ackAttr = xSourceXML.CreateAttribute("RfcEmisor")
                    ackElementFrmted.Attributes.Append(ackAttr)
                    ackElementFrmted.SetAttribute(ackAttr.Name, ackElement.Attributes("RfcEmisor").Value)

                    xSourceXML.AppendChild(ackElementFrmted)

                    dclaration = xSourceXML.CreateXmlDeclaration("1.0", "utf-8", Nothing)

                    UTF8withoutBOM = New UTF8Encoding(False)

                    msXML = New MemoryStream
                    writer = New XmlTextWriter(msXML, UTF8withoutBOM)
                    xSourceXML.Save(writer)

                    xSourceXML.Save(sDirectorioCANCELACIONES)


                    sCancelStatus = cancellationResponse.cancelQueryData.cancelStatus
                    sIsCancelable = cancellationResponse.cancelQueryData.isCancelable
                    sStatus = cancellationResponse.cancelQueryData.statusCode

                    sResultMessage = cancellationResponse.cancelQueryData.isCancelable + " - " +
                cancellationResponse.cancelQueryData.cancelStatus + " - " + cancellationResponse.status + " - " +
                "... Folio procesado: " + cancellationResponse.uuid + " "

                    Funciones.Genericas.MostrarMensaje("Cancelación - " + sResultMessage, Variables.Globales.FormasMensajes.BarraEstado)

                    Select Case cancellationResponse.status
                        Case "300"
                            Funciones.Genericas.MostrarMensaje("Cancelación - Usuario No Válido.", Variables.Globales.FormasMensajes.BarraEstado)
                        Case "301"
                            Funciones.Genericas.MostrarMensaje("Cancelación - XML Mal Formado.", Variables.Globales.FormasMensajes.BarraEstado)
                        Case "302"
                            Funciones.Genericas.MostrarMensaje("Cancelación - Sello Mal Formado.", Variables.Globales.FormasMensajes.BarraEstado)
                        Case "304"
                            Funciones.Genericas.MostrarMensaje("Cancelación - Certificado Revocado o Caduco.", Variables.Globales.FormasMensajes.BarraEstado)
                        Case "305"
                            Funciones.Genericas.MostrarMensaje("Cancelación - Certificado Inválido.", Variables.Globales.FormasMensajes.BarraEstado)
                        Case "310"
                            Funciones.Genericas.MostrarMensaje("Cancelación - CSD Inválido.", Variables.Globales.FormasMensajes.BarraEstado)
                        Case "201"
                            Funciones.Genericas.MostrarMensaje("Cancelación - Solicitud de cancelación recibida.", Variables.Globales.FormasMensajes.BarraEstado)
                        Case "202"
                            Funciones.Genericas.MostrarMensaje("Cancelación - Folio Fiscal Previamente Cancelado.", Variables.Globales.FormasMensajes.BarraEstado)
                        Case "203"
                            Funciones.Genericas.MostrarMensaje("Cancelación - Folio Fiscal No Correspondiente al Emisor.", Variables.Globales.FormasMensajes.BarraEstado)
                        Case "204"
                            Funciones.Genericas.MostrarMensaje("Cancelación - Folio Fiscal No Aplicable a Cancelación.", Variables.Globales.FormasMensajes.BarraEstado)
                        Case "205"
                            Funciones.Genericas.MostrarMensaje("Cancelación - Folio Fiscal No Existente.", Variables.Globales.FormasMensajes.BarraEstado)
                        Case "206"
                            Funciones.Genericas.MostrarMensaje("Cancelación - UUID no corresponde a un CFDI del Sector Primario.", Variables.Globales.FormasMensajes.BarraEstado)
                        Case "207"
                            Funciones.Genericas.MostrarMensaje("Cancelación - Folio sustitución Inválido.", Variables.Globales.FormasMensajes.BarraEstado)
                        Case "208"
                            Funciones.Genericas.MostrarMensaje("Cancelación - La Fecha de Solicitud de Cancelación es mayor a la fecha de declaración.", Variables.Globales.FormasMensajes.BarraEstado)
                        Case "209"
                            Funciones.Genericas.MostrarMensaje("Cancelación - La Fecha de Solicitud de Cancelación límite para factura global.", Variables.Globales.FormasMensajes.BarraEstado)
                        Case "311"
                            Funciones.Genericas.MostrarMensaje("Cancelación - Clave de motivo de cancelación no válida.", Variables.Globales.FormasMensajes.BarraEstado)
                        Case "312"
                            Funciones.Genericas.MostrarMensaje("Cancelación - UUID no relacionado de acuerdo a la clave de motivo de cancelación.", Variables.Globales.FormasMensajes.BarraEstado)
                    End Select

                Else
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
                Funciones.Genericas.LiberaObjeto(sboForma)
            End Try
        End Function



        Private Function GenerarXML(ByVal sDirectorioXML As String, ByVal bVentanaCargada As Boolean, ByVal sFormaUID As String, ByVal sTipo As String, ByRef XMLDocumento As XmlDocument, ByRef sError As String) As Boolean

            Dim iDecimalesImportes As Integer
            Dim iDecimalesTasaCuota As Integer = 6
            Dim iIndice1 As Integer
            Dim iIndice2 As Integer
            Dim iIndice3 As Integer
            Dim iContadorLineaRetenciones As Integer
            Dim iContadorLineaTraslados As Integer
            Dim iDocEntry As Integer
            Dim sFechaHora As String
            Dim sQuery As SupportLayer.ST.ConsultaSQL
            Dim sCodRelacionActual As String = String.Empty

            Dim sTipoComprobante As String

            Dim TipoDocOrigen As String
            Dim bLineaTieneTraslados As Boolean
            Dim bLineaTieneRetenciones As Boolean
            Dim bNodoImpuestosDocPagoAbierto As Boolean
            Dim bNodoImpuestosPagoAbierto As Boolean
            Dim xmlCFDI As BXP.FormatoXML
            Dim sboForma As Form = Nothing
            Dim sboConsultaHeader As Recordset = Nothing
            Dim sboConsultaRelacionados As Recordset = Nothing
            Dim sboConsultaConceptos As Recordset = Nothing

            Dim iDocEntryD As Integer

            Dim sboConsultaConceptosPedimento As Recordset = Nothing

            Dim sboConsultaImpuestosLinea As Recordset = Nothing
            Dim sboConsultaImpuestosTotales As Recordset = Nothing
            Dim sboConsultaImpuestos As Recordset = Nothing
            Dim sboConsultaParteLinea As Recordset = Nothing
            Dim sboConsultaPago As Recordset = Nothing
            Dim sboConsultaDoctoRelacionados As Recordset = Nothing
            Dim sboConsultaImpDocRelacionadoAPago As Recordset = Nothing
            Dim sboConsultaImpuestoP As Recordset = Nothing

            Dim sboConsultaAddenda As Recordset = Nothing
            Dim sboConsultaAddenda_01 As Recordset = Nothing
            Dim sboConsultaAddenda_02 As Recordset = Nothing

            Dim Addenda As String = ""

            Try
                Funciones.Genericas.MostrarMensaje("Generando XML...", Variables.Globales.FormasMensajes.BarraEstado)

                'Nos aseguramos de tener el DocEntry dependiendo de donde se realizó la lamada a la función
                If bVentanaCargada Then
                    'Recuperamos form
                    sboForma = Variables.Globales.UI_API.Forms.Item(sFormaUID)

                    iDocEntry = CType(sboForma.Items.Item("etIdTimb").Specific, EditText).Value.Trim
                    iDocEntryD = CType(sboForma.Items.Item("etDcEntOrg").Specific, EditText).Value.Trim
                Else
                    iDocEntry = iDocEntryCFDI
                    iDocEntryD = iDocEntryDocumento
                End If

                If iDocEntry <= 0 Then
                    Throw New Exception("Error al recuperar el DocEntry del UDO CFDI, contacte a desarrollo")
                End If

                'Inicializamos el XML


                'Obtenemos los datos de cabecera
                sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_Header.sql")

                sQuery.Value = sQuery.Value.Replace("@1", iDocEntry.ToString)

                sboConsultaHeader = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                sboConsultaHeader.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                If sboConsultaHeader.RecordCount = 0 Then
                    Throw New Exception("No se lograron obtener los datos de cabecera, contacte a desarrollo")
                End If

                sTipoComprobante = sboConsultaHeader.Fields.Item("TipoDeComprobante").Value.ToString.Trim
                TipoDocOrigen = sboConsultaHeader.Fields.Item("TipoDocOrigen").Value.ToString.Trim

                If TipoDocOrigen = "CP" Or TipoDocOrigen = "TS" Then
                    xmlCFDI = New BXP.FormatoXML("")
                Else
                    xmlCFDI = New BXP.FormatoXML()
                End If



                iDecimalesImportes = CInt(sboConsultaHeader.Fields.Item("NumDecimales").Value.ToString.Trim)

                xmlCFDI.Comprobante(FormatoXML.AccionesNodo.Abrir)



                xmlCFDI.Atributo("Comprobante", "Version", sboConsultaHeader.Fields.Item("Version").Value.ToString.Trim, True)
                xmlCFDI.Atributo("Comprobante", "Serie", sboConsultaHeader.Fields.Item("Serie").Value.ToString.Trim)
                xmlCFDI.Atributo("Comprobante", "Folio", sboConsultaHeader.Fields.Item("Folio").Value.ToString.Trim)

                sSerie = sboConsultaHeader.Fields.Item("Serie").Value.ToString.Trim

                If sboConsultaHeader.Fields.Item("Hora").Value.ToString.Trim.Length = 3 Then
                    sFechaHora = String.Format("{0}T0{1}:{2}:00", sboConsultaHeader.Fields.Item("Fecha").Value.ToString.Trim, sboConsultaHeader.Fields.Item("Hora").Value.ToString.Trim.Substring(0, 1), sboConsultaHeader.Fields.Item("Hora").Value.ToString.Trim.Substring(1, 2))
                ElseIf sboConsultaHeader.Fields.Item("Hora").Value.ToString.Trim = "0" Then
                    sFechaHora = String.Format("{0}T00:00:00", sboConsultaHeader.Fields.Item("Fecha").Value.ToString.Trim)
                ElseIf sboConsultaHeader.Fields.Item("Hora").Value.ToString.Trim.Length = 4 Then
                    sFechaHora = String.Format("{0}T{1}:{2}:00", sboConsultaHeader.Fields.Item("Fecha").Value.ToString.Trim, sboConsultaHeader.Fields.Item("Hora").Value.ToString.Trim.Substring(0, 2), sboConsultaHeader.Fields.Item("Hora").Value.ToString.Trim.Substring(2, 2))
                Else
                    sFechaHora = String.Format("{0}T00:{1}:00", sboConsultaHeader.Fields.Item("Fecha").Value.ToString.Trim, sboConsultaHeader.Fields.Item("Hora").Value.ToString.Trim)
                End If

                xmlCFDI.Atributo("Comprobante", "Fecha", sFechaHora, True)

                xmlCFDI.Atributo("Comprobante", "Sello", String.Empty, True)

                If sTipoComprobante <> "P" Then
                    xmlCFDI.Atributo("Comprobante", "FormaPago", sboConsultaHeader.Fields.Item("FormaPago").Value.ToString.Trim)
                End If

                xmlCFDI.Atributo("Comprobante", "NoCertificado", String.Empty, True)
                xmlCFDI.Atributo("Comprobante", "Certificado", String.Empty, True)

                If sTipoComprobante <> "P" Then
                    xmlCFDI.Atributo("Comprobante", "CondicionesDePago", sboConsultaHeader.Fields.Item("CondicionesDePago").Value.ToString.Trim)
                End If

                xmlCFDI.Atributo("Comprobante", "SubTotal", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesImportes, sboConsultaHeader.Fields.Item("SubTotal").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)

                If sTipoComprobante <> "P" Then
                    xmlCFDI.Atributo("Comprobante", "Descuento", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesImportes, sboConsultaHeader.Fields.Item("Descuento").Value.ToString.Trim, sError), False, FormatoXML.TiposCampo.Numerico)
                End If

                xmlCFDI.Atributo("Comprobante", "Moneda", sboConsultaHeader.Fields.Item("Moneda").Value.ToString.Trim, True)

                If sTipoComprobante <> "P" And sTipoComprobante <> "T" Then
                    'Si el valor es 1.00 se debe dejar en 1
                    If CDbl(Funciones.Genericas.ColocaDecimales_StrToStr(4, sboConsultaHeader.Fields.Item("TipoCambio").Value.ToString.Trim, sError)) = 1 Then
                        xmlCFDI.Atributo("Comprobante", "TipoCambio", "1", False, FormatoXML.TiposCampo.Numerico)
                    Else
                        xmlCFDI.Atributo("Comprobante", "TipoCambio", Funciones.Genericas.ColocaDecimales_StrToStr(4, sboConsultaHeader.Fields.Item("TipoCambio").Value.ToString.Trim, sError), False, FormatoXML.TiposCampo.Numerico)
                    End If
                End If

                xmlCFDI.Atributo("Comprobante", "Total", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesImportes, sboConsultaHeader.Fields.Item("Total").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                xmlCFDI.Atributo("Comprobante", "TipoDeComprobante", sboConsultaHeader.Fields.Item("TipoDeComprobante").Value.ToString.Trim, True)
                xmlCFDI.Atributo("Comprobante", "Exportacion", sboConsultaHeader.Fields.Item("Exportacion").Value.ToString.Trim, True)

                If sTipoComprobante <> "P" Then
                    xmlCFDI.Atributo("Comprobante", "MetodoPago", sboConsultaHeader.Fields.Item("MetodoPago").Value.ToString.Trim)
                End If

                xmlCFDI.Atributo("Comprobante", "LugarExpedicion", sboConsultaHeader.Fields.Item("LugarExpedicion").Value.ToString.Trim, True)
                xmlCFDI.Atributo("Comprobante", "Confirmacion", sboConsultaHeader.Fields.Item("Confirmacion").Value.ToString.Trim)

                If sTipoComprobante <> "P" Then
                    If sboConsultaHeader.Fields.Item("Periodicidad").Value.ToString.Trim <> String.Empty AndAlso sboConsultaHeader.Fields.Item("Meses").Value.ToString.Trim <> String.Empty Then
                        xmlCFDI.InformacionGlobal(FormatoXML.AccionesNodo.Abrir)

                        xmlCFDI.Atributo("InformacionGlobal", "Periodicidad", sboConsultaHeader.Fields.Item("Periodicidad").Value.ToString.Trim, True)
                        xmlCFDI.Atributo("InformacionGlobal", "Meses", sboConsultaHeader.Fields.Item("Meses").Value.ToString.Trim, True)
                        xmlCFDI.Atributo("InformacionGlobal", "Año", sboConsultaHeader.Fields.Item("Año").Value.ToString.Trim, True, FormatoXML.TiposCampo.Entero)

                        xmlCFDI.InformacionGlobal(FormatoXML.AccionesNodo.Cerrar)
                    End If
                End If

                'Obtenemos los datos de CFDI relacionados
                sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_DocRelacionados.sql")

                sQuery.Value = sQuery.Value.Replace("@1", iDocEntry.ToString)

                sboConsultaRelacionados = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                sboConsultaRelacionados.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                If sboConsultaRelacionados.RecordCount > 0 Then
                    sboConsultaRelacionados.MoveFirst()

                    Dim TipoRelacion As String = sboConsultaRelacionados.Fields.Item("TipoRelacionCod").Value.ToString.Trim
                    Dim ContRelacion As Integer = 0



                    xmlCFDI.CfdiRelacionados(FormatoXML.AccionesNodo.Abrir)
                    xmlCFDI.Atributo("CFDIRelacionados", "TipoRelacion", sboConsultaRelacionados.Fields.Item("TipoRelacionCod").Value.ToString.Trim, True)



                    'for el cual revice los tipos de relacion 

                    For iIndice1 = 0 To sboConsultaRelacionados.RecordCount - 1
                        If Not TipoRelacion = sboConsultaRelacionados.Fields.Item("TipoRelacionCod").Value.ToString.Trim Then
                            xmlCFDI.CfdiRelacionados(FormatoXML.AccionesNodo.Cerrar)
                            TipoRelacion = sboConsultaRelacionados.Fields.Item("TipoRelacionCod").Value.ToString.Trim
                            xmlCFDI.CfdiRelacionados(FormatoXML.AccionesNodo.Abrir)
                            xmlCFDI.Atributo("CFDIRelacionados", "TipoRelacion", sboConsultaRelacionados.Fields.Item("TipoRelacionCod").Value.ToString.Trim, True)
                        End If

                        xmlCFDI.CfdiRelacionado(FormatoXML.AccionesNodo.Abrir)

                        xmlCFDI.Atributo("CfdiRelacionado", "UUID", sboConsultaRelacionados.Fields.Item("UUID").Value.ToString.Trim, True)

                        xmlCFDI.CfdiRelacionado(FormatoXML.AccionesNodo.Cerrar)

                        sCodRelacionActual = sboConsultaRelacionados.Fields.Item("TipoRelacionCod").Value.ToString.Trim

                        sboConsultaRelacionados.MoveNext()
                    Next

                    xmlCFDI.CfdiRelacionados(FormatoXML.AccionesNodo.Cerrar)
                End If

                xmlCFDI.Emisor(FormatoXML.AccionesNodo.Abrir)

                xmlCFDI.Atributo("Emisor", "Rfc", sboConsultaHeader.Fields.Item("RfcE").Value.ToString.Trim, True)
                xmlCFDI.Atributo("Emisor", "Nombre", sboConsultaHeader.Fields.Item("NombreE").Value.ToString.Trim, True)
                xmlCFDI.Atributo("Emisor", "RegimenFiscal", sboConsultaHeader.Fields.Item("RegimenFiscalE").Value.ToString.Trim, True)

                If sTipoComprobante <> "P" Then
                    xmlCFDI.Atributo("Emisor", "FacAtrAdquirente", sboConsultaHeader.Fields.Item("FacAtrAdquirenteE").Value.ToString.Trim)
                End If

                xmlCFDI.Emisor(FormatoXML.AccionesNodo.Cerrar)

                xmlCFDI.Receptor(FormatoXML.AccionesNodo.Abrir)

                xmlCFDI.Atributo("Receptor", "Rfc", sboConsultaHeader.Fields.Item("RfcR").Value.ToString.Trim, True)
                xmlCFDI.Atributo("Receptor", "Nombre", sboConsultaHeader.Fields.Item("NombreR").Value.ToString.Trim, True)

                If sboConsultaHeader.Fields.Item("ResidenciaFiscalR").Value.ToString.Trim <> "MEX" Then
                    xmlCFDI.Atributo("Receptor", "DomicilioFiscalReceptor", sboConsultaHeader.Fields.Item("LugarExpedicion").Value.ToString.Trim, True)
                Else
                    xmlCFDI.Atributo("Receptor", "DomicilioFiscalReceptor", sboConsultaHeader.Fields.Item("DomicilioFiscalReceptorR").Value.ToString.Trim, True)
                End If



                'Si le colocan país MEX no se pone
                If sboConsultaHeader.Fields.Item("ResidenciaFiscalR").Value.ToString.Trim <> "MEX" Then
                    xmlCFDI.Atributo("Receptor", "ResidenciaFiscal", sboConsultaHeader.Fields.Item("ResidenciaFiscalR").Value.ToString.Trim)
                End If



                xmlCFDI.Atributo("Receptor", "NumRegIdTrib", sboConsultaHeader.Fields.Item("NumRegIdTribR").Value.ToString.Trim)
                xmlCFDI.Atributo("Receptor", "RegimenFiscalReceptor", sboConsultaHeader.Fields.Item("RegimenFiscalReceptorR").Value.ToString.Trim, True)

                Dim RfcReceptor As String = sboConsultaHeader.Fields.Item("RfcR").Value.ToString.Trim

                If sboConsultaHeader.Fields.Item("ResidenciaFiscalR").Value.ToString.Trim <> "MEX" And sboConsultaHeader.Fields.Item("ResidenciaFiscalR").Value.ToString.Trim <> "MX" Then
                    If sTipoComprobante = "P" Then
                        xmlCFDI.Atributo("Receptor", "UsoCFDI", "CP01", True)
                    Else
                        xmlCFDI.Atributo("Receptor", "UsoCFDI", "S01", True)
                    End If

                Else
                    If sTipoComprobante = "P" Then
                        xmlCFDI.Atributo("Receptor", "UsoCFDI", "CP01", True)
                    Else
                        If Not sTipoComprobante = "T" Then
                            If Not RfcReceptor = "XEXX010101000" And Not RfcReceptor = "XAXX010101000" Then
                                xmlCFDI.Atributo("Receptor", "UsoCFDI", sboConsultaHeader.Fields.Item("UsoCFDI").Value.ToString.Trim, True)
                            Else
                                xmlCFDI.Atributo("Receptor", "UsoCFDI", "S01", True)
                            End If
                        Else
                            xmlCFDI.Atributo("Receptor", "UsoCFDI", "S01", True)
                        End If
                    End If


                End If


                xmlCFDI.Receptor(FormatoXML.AccionesNodo.Cerrar)

                'Obtenemos los datos de conceptos
                sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_Conceptos.sql")

                sQuery.Value = sQuery.Value.Replace("@1", iDocEntry.ToString)

                sboConsultaConceptos = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                sboConsultaConceptos.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                If sboConsultaConceptos.RecordCount = 0 Then
                    Throw New Exception("No se lograron obtener los datos de conceptos, contacte a desarrollo")
                End If

                xmlCFDI.Conceptos(FormatoXML.AccionesNodo.Abrir)

                'Hacemos ciclo por concepto
                sboConsultaConceptos.MoveFirst()

                Dim Obj_Imp As String = "0"

                For iIndice1 = 0 To sboConsultaConceptos.RecordCount - 1
                    xmlCFDI.Concepto(FormatoXML.AccionesNodo.Abrir)

                    xmlCFDI.Atributo("Concepto", "ClaveProdServ", sboConsultaConceptos.Fields.Item("ClaveProdServ").Value.ToString.Trim, True)

                    If sTipoComprobante <> "P" Then
                        xmlCFDI.Atributo("Concepto", "NoIdentificacion", sboConsultaConceptos.Fields.Item("NoIdentificacion").Value.ToString.Trim)
                    End If

                    If sTipoComprobante = "P" Then
                        xmlCFDI.Atributo("Concepto", "Cantidad", Funciones.Genericas.ColocaDecimales_StrToStr(0, sboConsultaConceptos.Fields.Item("Cantidad").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                    Else
                        xmlCFDI.Atributo("Concepto", "Cantidad", Funciones.Genericas.ColocaDecimales_StrToStr(6, sboConsultaConceptos.Fields.Item("Cantidad").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                    End If


                    xmlCFDI.Atributo("Concepto", "ClaveUnidad", sboConsultaConceptos.Fields.Item("ClaveUnidad").Value.ToString.Trim, True)

                    If sTipoComprobante <> "P" Then
                        xmlCFDI.Atributo("Concepto", "Unidad", sboConsultaConceptos.Fields.Item("Unidad").Value.ToString.Trim)
                    End If


                    sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_Parte_PorLinea.sql")

                    sQuery.Value = sQuery.Value.Replace("@1", iDocEntry.ToString)
                    sQuery.Value = sQuery.Value.Replace("@2", sboConsultaConceptos.Fields.Item("Linea").Value.ToString.Trim)

                    sboConsultaConceptosPedimento = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                    sboConsultaConceptosPedimento.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    sboConsultaConceptosPedimento.MoveFirst()

                    If sboConsultaConceptosPedimento.RecordCount > 0 Then
                        If sboConsultaConceptosPedimento.Fields.Item("IMPO").Value.ToString.Trim = "N" Then
                            xmlCFDI.Atributo("Concepto", "Descripcion", sboConsultaConceptos.Fields.Item("Descripcion").Value.ToString.Trim, True)

                        Else
                            xmlCFDI.Atributo("Concepto", "Descripcion", sboConsultaConceptos.Fields.Item("Descripcion").Value.ToString.Trim + " / " + sboConsultaConceptosPedimento.Fields.Item("NoIdentificacion").Value.ToString.Trim + " / " + sboConsultaConceptosPedimento.Fields.Item("Fecha").Value.ToString.Trim + " / " + sboConsultaConceptosPedimento.Fields.Item("ADUANA").Value.ToString.Trim, True)
                        End If
                        'xmlCFDI.Atributo("Concepto", "Descripcion", sboConsultaConceptos.Fields.Item("Descripcion").Value.ToString.Trim + " / " + sboConsultaConceptosPedimento.Fields.Item("NoIdentificacion").Value.ToString.Trim + " / " + sboConsultaConceptosPedimento.Fields.Item("Fecha").Value.ToString.Trim + " / " + sboConsultaConceptosPedimento.Fields.Item("ADUANA").Value.ToString.Trim, True)
                    Else
                        xmlCFDI.Atributo("Concepto", "Descripcion", sboConsultaConceptos.Fields.Item("Descripcion").Value.ToString.Trim, True)
                    End If

                    If True Then
                        'xmlCFDI.Atributo("Concepto", "Descripcion", sboConsultaConceptos.Fields.Item("Descripcion").Value.ToString.Trim, True)
                        If CDbl(sboConsultaConceptos.Fields.Item("ValorUnitario").Value.ToString.Trim) = 0 Then
                            xmlCFDI.Atributo("Concepto", "ValorUnitario", Funciones.Genericas.ColocaDecimales_StrToStr(0, sboConsultaConceptos.Fields.Item("ValorUnitario").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                        Else
                            xmlCFDI.Atributo("Concepto", "ValorUnitario", Funciones.Genericas.ColocaDecimales_StrToStr(4, sboConsultaConceptos.Fields.Item("ValorUnitario").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                        End If
                        'xmlCFDI.Atributo("Concepto", "ValorUnitario", Funciones.Genericas.ColocaDecimales_StrToStr(4, sboConsultaConceptos.Fields.Item("ValorUnitario").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                        If CDbl(sboConsultaConceptos.Fields.Item("Importe").Value.ToString.Trim) = 0 Then
                            xmlCFDI.Atributo("Concepto", "Importe", Funciones.Genericas.ColocaDecimales_StrToStr(0, sboConsultaConceptos.Fields.Item("Importe").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                        Else
                            xmlCFDI.Atributo("Concepto", "Importe", Funciones.Genericas.ColocaDecimales_StrToStr(4, sboConsultaConceptos.Fields.Item("Importe").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                        End If


                        If sTipoComprobante <> "P" Then
                            xmlCFDI.Atributo("Concepto", "Descuento", Funciones.Genericas.ColocaDecimales_StrToStr(6, sboConsultaConceptos.Fields.Item("Descuento").Value.ToString.Trim, sError), False, FormatoXML.TiposCampo.Numerico)
                        End If

                        Dim ObjectImp As String = sboConsultaConceptos.Fields.Item("ObjetoImp").Value.ToString.Trim

                        If Not RfcReceptor = "XEXX010101000" Then
                            'En caso del cambio de arriba estar correcto, quitar condicional de abajo
                            If sTipoComprobante <> "T" Then
                                xmlCFDI.Atributo("Concepto", "ObjetoImp", sboConsultaConceptos.Fields.Item("ObjetoImp").Value.ToString.Trim, True)
                            Else
                                xmlCFDI.Atributo("Concepto", "ObjetoImp", "01", True)
                            End If

                        Else
                            xmlCFDI.Atributo("Concepto", "ObjetoImp", ObjectImp, True)
                        End If

                        'If Not RfcReceptor = "XEXX010101000" And Not TipoDocOrigen = "CP" Then
                        If Not ObjectImp = "01" And (Not TipoDocOrigen = "CP" Or Not TipoDocOrigen = "TS") Then
                            Obj_Imp = "1"
                            If sTipoComprobante <> "P" And sTipoComprobante <> "T" Then
                                'Obtenemos los datos de Impuestos de cada concepto
                                sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_Impuestos_PorLinea.sql")

                                sQuery.Value = sQuery.Value.Replace("@1", iDocEntry.ToString)
                                sQuery.Value = sQuery.Value.Replace("@2", sboConsultaConceptos.Fields.Item("Linea").Value.ToString.Trim)

                                sboConsultaImpuestosLinea = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                                sboConsultaImpuestosLinea.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                                If sboConsultaImpuestosLinea.RecordCount > 0 And ObjectImp = "02" Then
                                    xmlCFDI.Impuestos(FormatoXML.AccionesNodo.Abrir)

                                    'Hacemos ciclo por impuesto
                                    iContadorLineaRetenciones = 0
                                    iContadorLineaTraslados = 0
                                    bLineaTieneTraslados = False
                                    bLineaTieneRetenciones = False

                                    sboConsultaImpuestosLinea.MoveFirst()

                                    For iIndice2 = 0 To sboConsultaImpuestosLinea.RecordCount - 1
                                        Select Case sboConsultaImpuestosLinea.Fields.Item("TipoImpuesto").Value.ToString.Trim
                                            Case "T"
                                                bLineaTieneTraslados = True
                                                iContadorLineaTraslados += 1

                                                If iContadorLineaTraslados = 1 Then
                                                    xmlCFDI.Traslados(FormatoXML.AccionesNodo.Abrir)
                                                End If

                                                xmlCFDI.Traslado(FormatoXML.AccionesNodo.Abrir)

                                                xmlCFDI.Atributo("Traslado", "Base", Funciones.Genericas.ColocaDecimales_StrToStr(4, sboConsultaImpuestosLinea.Fields.Item("Base").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                                                xmlCFDI.Atributo("Traslado", "Impuesto", sboConsultaImpuestosLinea.Fields.Item("Impuesto").Value.ToString.Trim, True)
                                                xmlCFDI.Atributo("Traslado", "TipoFactor", sboConsultaImpuestosLinea.Fields.Item("TipoFactor").Value.ToString.Trim, True)

                                                If Not sboConsultaImpuestosLinea.Fields.Item("TipoFactor").Value.ToString.Trim = "Exento" Then
                                                    xmlCFDI.Atributo("Traslado", "TasaOCuota", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesTasaCuota, sboConsultaImpuestosLinea.Fields.Item("TasaOCuota").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                                                    xmlCFDI.Atributo("Traslado", "Importe", Funciones.Genericas.ColocaDecimales_StrToStr(4, sboConsultaImpuestosLinea.Fields.Item("Importe").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                                                End If

                                                xmlCFDI.Traslado(FormatoXML.AccionesNodo.Cerrar)


                                            Case "R"
                                                bLineaTieneRetenciones = True
                                                iContadorLineaRetenciones += 1

                                                If iContadorLineaRetenciones = 1 Then
                                                    xmlCFDI.Retenciones(FormatoXML.AccionesNodo.Abrir)
                                                End If

                                                xmlCFDI.Retencion(FormatoXML.AccionesNodo.Abrir)

                                                xmlCFDI.Atributo("Retencion", "Base", Funciones.Genericas.ColocaDecimales_StrToStr(4, sboConsultaImpuestosLinea.Fields.Item("Base").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                                                xmlCFDI.Atributo("Retencion", "Impuesto", sboConsultaImpuestosLinea.Fields.Item("Impuesto").Value.ToString.Trim, True)
                                                xmlCFDI.Atributo("Retencion", "TipoFactor", sboConsultaImpuestosLinea.Fields.Item("TipoFactor").Value.ToString.Trim, True)
                                                xmlCFDI.Atributo("Retencion", "TasaOCuota", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesTasaCuota, sboConsultaImpuestosLinea.Fields.Item("TasaOCuota").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                                                xmlCFDI.Atributo("Retencion", "Importe", Funciones.Genericas.ColocaDecimales_StrToStr(4, sboConsultaImpuestosLinea.Fields.Item("Importe").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)

                                                xmlCFDI.Retencion(FormatoXML.AccionesNodo.Cerrar)
                                        End Select

                                        sboConsultaImpuestosLinea.MoveNext()
                                    Next

                                    If bLineaTieneTraslados Then
                                        xmlCFDI.Traslados(FormatoXML.AccionesNodo.Cerrar)
                                    End If

                                    If bLineaTieneRetenciones Then
                                        xmlCFDI.Retenciones(FormatoXML.AccionesNodo.Cerrar)
                                    End If

                                    xmlCFDI.Impuestos(FormatoXML.AccionesNodo.Cerrar)
                                End If

                            End If

                            'Obtenemos los datos de Parte de cada concepto
                            sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_Parte_PorLinea.sql")

                            sQuery.Value = sQuery.Value.Replace("@1", iDocEntry.ToString)
                            sQuery.Value = sQuery.Value.Replace("@2", sboConsultaConceptos.Fields.Item("Linea").Value.ToString.Trim)

                            Funciones.Genericas.MostrarMensaje("Parte - " + iDocEntry.ToString, Variables.Globales.FormasMensajes.BarraEstado)
                            Funciones.Genericas.MostrarMensaje("Parte - " + sboConsultaConceptos.Fields.Item("Linea").Value.ToString.Trim, Variables.Globales.FormasMensajes.BarraEstado)

                            sboConsultaParteLinea = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                            sboConsultaParteLinea.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                            sboConsultaParteLinea.MoveFirst()

                            If sboConsultaParteLinea.RecordCount > 0 Then

                                For iIndice2 = 0 To sboConsultaParteLinea.RecordCount - 1
                                    If Not String.IsNullOrEmpty(sboConsultaParteLinea.Fields.Item("ADUANA").Value.ToString.Trim) Then
                                        If sboConsultaConceptosPedimento.Fields.Item("IMPO").Value.ToString.Trim = "N" Then
                                            'Else
                                            xmlCFDI.InformacionAduanera(FormatoXML.AccionesNodo.Abrir, sboConsultaParteLinea.Fields.Item("ADUANA").Value.ToString.Trim.Replace("-", "  "))
                                            xmlCFDI.InformacionAduanera(FormatoXML.AccionesNodo.Cerrar, "")
                                        End If

                                    End If

                                    sboConsultaParteLinea.MoveNext()
                                Next
                            End If

                            sboConsultaParteLinea.MoveFirst()

                            If sboConsultaParteLinea.RecordCount > 0 Then

                                For iIndice2 = 0 To sboConsultaParteLinea.RecordCount - 1
                                    If sboConsultaConceptosPedimento.Fields.Item("IMPO").Value.ToString.Trim = "N" Then
                                    Else
                                        xmlCFDI.Parte(FormatoXML.AccionesNodo.Abrir)

                                        xmlCFDI.Atributo("Parte", "ClaveProdServ", sboConsultaParteLinea.Fields.Item("ClaveProdServ").Value.ToString.Trim, True)
                                        xmlCFDI.Atributo("Parte", "NoIdentificacion", sboConsultaParteLinea.Fields.Item("NoIdentificacion").Value.ToString.Trim)
                                        xmlCFDI.Atributo("Parte", "Cantidad", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesImportes, sboConsultaParteLinea.Fields.Item("Cantidad").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                                        xmlCFDI.Atributo("Parte", "Unidad", sboConsultaParteLinea.Fields.Item("CodUnidad").Value.ToString.Trim)
                                        xmlCFDI.Atributo("Parte", "Descripcion", sboConsultaParteLinea.Fields.Item("Descripcion").Value.ToString.Trim, True)

                                        If CDbl(sboConsultaParteLinea.Fields.Item("ValorUnitario").Value.ToString.Trim) <> 0 Then
                                            xmlCFDI.Atributo("Parte", "ValorUnitario", Funciones.Genericas.ColocaDecimales_StrToStr(4, sboConsultaParteLinea.Fields.Item("ValorUnitario").Value.ToString.Trim, sError), False, FormatoXML.TiposCampo.Numerico)
                                            xmlCFDI.Atributo("Parte", "Importe", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesImportes, sboConsultaParteLinea.Fields.Item("Importe").Value.ToString.Trim, sError), False, FormatoXML.TiposCampo.Numerico)
                                        End If

                                        If Not String.IsNullOrEmpty(sboConsultaParteLinea.Fields.Item("ADUANA").Value.ToString.Trim) Then
                                            If sboConsultaConceptosPedimento.Fields.Item("IMPO").Value.ToString.Trim = "N" Then
                                            Else
                                                xmlCFDI.InformacionAduaneraKit(FormatoXML.AccionesNodo.Abrir, sboConsultaParteLinea.Fields.Item("ADUANA").Value.ToString.Trim.Replace("-", "  "))
                                                xmlCFDI.InformacionAduaneraKit(FormatoXML.AccionesNodo.Cerrar, "")
                                            End If
                                        End If

                                        xmlCFDI.Parte(FormatoXML.AccionesNodo.Cerrar)
                                    End If


                                    sboConsultaParteLinea.MoveNext()
                                Next
                            End If
                        End If

                        'If Not String.IsNullOrEmpty(sboConsultaConceptos.Fields.Item("U_BXP_INM_CUPR").Value.ToString.Trim) Then
                        '    xmlCFDI.CuentaPredial(FormatoXML.AccionesNodo.Abrir, sboConsultaConceptos.Fields.Item("U_BXP_INM_CUPR").Value.ToString.Trim)
                        '    xmlCFDI.CuentaPredial(FormatoXML.AccionesNodo.Cerrar, "")
                        'End If

                    End If


                    xmlCFDI.Concepto(FormatoXML.AccionesNodo.Cerrar)

                    sboConsultaConceptos.MoveNext()
                Next

                xmlCFDI.Conceptos(FormatoXML.AccionesNodo.Cerrar)



                If sTipoComprobante <> "P" And (Not TipoDocOrigen = "CP" Or Not TipoDocOrigen = "TS") Then
                    'Obtenemos los datos de Impuestos totales
                    sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_Impuestos_Totales.sql")

                    sQuery.Value = sQuery.Value.Replace("@1", iDocEntry.ToString)

                    sboConsultaImpuestosTotales = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaImpuestosTotales.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)



                    'If sboConsultaImpuestosTotales.RecordCount = 0 Then
                    'Throw New Exception("No se lograron obtener los datos totales de los impuestos, contacte a desarrollo")
                    'End If

                    sboConsultaImpuestosTotales.MoveFirst()

                    'If CDbl(sboConsultaImpuestosTotales.Fields.Item("TotalImpuestosTrasladados").Value.ToString) > 0 OrElse CDbl(sboConsultaImpuestosTotales.Fields.Item("TotalImpuestosRetenidos").Value.ToString) > 0 Then

                    'If Not RfcReceptor = "XEXX010101000" Then

                    If Obj_Imp = "1" And sTipoComprobante <> "T" Then

                        If CDbl(sboConsultaImpuestosTotales.Fields.Item("TotalImpuestosTrasladados").Value.ToString) >= 0 OrElse CDbl(sboConsultaImpuestosTotales.Fields.Item("TotalImpuestosRetenidos").Value.ToString) > 0 Then
                            Funciones.Genericas.MostrarMensaje("XML... Impuestos", Variables.Globales.FormasMensajes.BarraEstado)
                            xmlCFDI.Impuestos_Totales(FormatoXML.AccionesNodo.Abrir)

                            xmlCFDI.Atributo("Impuestos_Totales", "TotalImpuestosRetenidos", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesImportes, sboConsultaImpuestosTotales.Fields.Item("TotalImpuestosRetenidos").Value.ToString, sError), False, FormatoXML.TiposCampo.Numerico)
                            'xmlCFDI.Atributo("Impuestos_Totales", "TotalImpuestosTrasladados", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesImportes, sboConsultaImpuestosTotales.Fields.Item("TotalImpuestosTrasladados").Value.ToString, sError), True, FormatoXML.TiposCampo.Numerico)

                            sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_Impuestos.sql")

                            sQuery.Value = sQuery.Value.Replace("@1", iDocEntry.ToString)

                            sboConsultaImpuestos = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                            sboConsultaImpuestos.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                            'If sboConsultaImpuestos.RecordCount = 0 Then
                            'Throw New Exception("Error al obtener las líneas de impuestos, contacte a desarrollo")
                            'End If

                            Dim Ban As Integer = 0

                            Funciones.Genericas.MostrarMensaje("XML... Impuestos - " + sboConsultaImpuestos.RecordCount.ToString, Variables.Globales.FormasMensajes.BarraEstado)

                            If sboConsultaImpuestos.RecordCount > 0 Then
                                sboConsultaImpuestos.MoveFirst()
                                For iIndice1 = 0 To sboConsultaImpuestos.RecordCount - 1
                                    Funciones.Genericas.MostrarMensaje("XML... TipoImpuesto - " + sboConsultaImpuestos.Fields.Item("TipoImpuesto").Value.ToString.Trim, Variables.Globales.FormasMensajes.BarraEstado)
                                    Select Case sboConsultaImpuestos.Fields.Item("TipoImpuesto").Value.ToString.Trim
                                        Case "T"
                                            If Not sboConsultaImpuestos.Fields.Item("TipoFactor").Value.ToString.Trim = "Exento" Then
                                                Funciones.Genericas.MostrarMensaje("XML... Contador ", Variables.Globales.FormasMensajes.BarraEstado)
                                                Ban = Ban + 1
                                            End If
                                    End Select

                                    sboConsultaImpuestos.MoveNext()

                                Next

                            End If

                            If Ban > 0 Then
                                Funciones.Genericas.MostrarMensaje("XML... Insertar Total de impuestos trasladados ", Variables.Globales.FormasMensajes.BarraEstado)
                                xmlCFDI.Atributo("Impuestos_Totales", "TotalImpuestosTrasladados", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesImportes, sboConsultaImpuestosTotales.Fields.Item("TotalImpuestosTrasladados").Value.ToString, sError), True, FormatoXML.TiposCampo.Numerico)
                            End If

                            If sboConsultaImpuestos.RecordCount > 0 Then
                                sboConsultaImpuestos.MoveFirst()

                                If CInt(sboConsultaImpuestosTotales.Fields.Item("TieneRetenciones").Value.ToString) > 0 Then
                                    xmlCFDI.Retenciones_Totales(FormatoXML.AccionesNodo.Abrir)
                                End If

                                'If CInt(sboConsultaImpuestosTotales.Fields.Item("TieneTraslados").Value.ToString) > 0 Then
                                xmlCFDI.Traslados_Totales(FormatoXML.AccionesNodo.Abrir)
                                'End If

                                Dim BanImpuestos As Boolean = False

                                For iIndice1 = 0 To sboConsultaImpuestos.RecordCount - 1
                                    Select Case sboConsultaImpuestos.Fields.Item("TipoImpuesto").Value.ToString.Trim
                                        Case "R"
                                            xmlCFDI.Retencion_Totales(FormatoXML.AccionesNodo.Abrir)

                                            xmlCFDI.Atributo("Retencion_Totales", "Impuesto", sboConsultaImpuestos.Fields.Item("Impuesto").Value.ToString.Trim, True)
                                            xmlCFDI.Atributo("Retencion_Totales", "Importe", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesImportes, sboConsultaImpuestos.Fields.Item("Importe").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)

                                            xmlCFDI.Retencion_Totales(FormatoXML.AccionesNodo.Cerrar)
                                        Case "T"
                                            xmlCFDI.Traslado_Totales(FormatoXML.AccionesNodo.Abrir)

                                            xmlCFDI.Atributo("Traslado_Totales", "Base", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesImportes, sboConsultaImpuestos.Fields.Item("Base").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                                            xmlCFDI.Atributo("Traslado_Totales", "Impuesto", sboConsultaImpuestos.Fields.Item("Impuesto").Value.ToString.Trim, True)
                                            xmlCFDI.Atributo("Traslado_Totales", "TipoFactor", sboConsultaImpuestos.Fields.Item("TipoFactor").Value.ToString.Trim, True)

                                            If Not sboConsultaImpuestos.Fields.Item("TipoFactor").Value.ToString.Trim = "Exento" Then
                                                xmlCFDI.Atributo("Traslado_Totales", "TasaOCuota", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesTasaCuota, sboConsultaImpuestos.Fields.Item("TasaOCuota").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                                                xmlCFDI.Atributo("Traslado_Totales", "Importe", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesImportes, sboConsultaImpuestos.Fields.Item("Importe").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                                            End If

                                            xmlCFDI.Traslado_Totales(FormatoXML.AccionesNodo.Cerrar)
                                    End Select

                                    sboConsultaImpuestos.MoveNext()
                                Next

                                If CInt(sboConsultaImpuestosTotales.Fields.Item("TieneRetenciones").Value.ToString) > 0 Then
                                    xmlCFDI.Retenciones_Totales(FormatoXML.AccionesNodo.Cerrar)
                                End If

                                'If CInt(sboConsultaImpuestosTotales.Fields.Item("TieneTraslados").Value.ToString) > 0 Then
                                xmlCFDI.Traslados_Totales(FormatoXML.AccionesNodo.Cerrar)
                                'End If

                                xmlCFDI.Impuestos_Totales(FormatoXML.AccionesNodo.Cerrar)
                            End If

                        End If
                    End If

                End If

                'Agregamos Addenda

                Funciones.Genericas.MostrarMensaje("Addenda LIV...", Variables.Globales.FormasMensajes.BarraEstado)


                Dim BXP_ADD_LIV As New BXP_ADD_Liverpool
                xmlCFDI = BXP_ADD_LIV.integrateAddenda(xmlCFDI, iDocEntry, sTipo)

                Funciones.Genericas.MostrarMensaje("Addenda SUB...", Variables.Globales.FormasMensajes.BarraEstado)


                Dim BXP_ADD_SUB As New BXP_ADD_Suburbia
                xmlCFDI = BXP_ADD_SUB.integrateAddenda(xmlCFDI, iDocEntry, sTipo)


                Dim BXP_COM_CIL As New BXP_COM_CIL

                xmlCFDI = BXP_COM_CIL.integrateComplement(xmlCFDI, "INV", iDocEntryD)


                If sTipo = "INV" Then
                    Dim BXP_COM_CE As New BXP_COM_CE
                    xmlCFDI = BXP_COM_CE.integrateComplement(xmlCFDI, iDocEntry)
                End If


                'Agregamos complemento de pago si se requiere

                Funciones.Genericas.MostrarMensaje("Pagos", Variables.Globales.FormasMensajes.BarraEstado)

                If sTipoComprobante = "P" Then
                    xmlCFDI.Complemento(FormatoXML.AccionesNodo.Abrir)

                    'Inicializamos el complemento
                    xmlCFDI.ComplementoPagos()

                    xmlCFDI.Pagos(FormatoXML.AccionesNodo.Abrir)

                    xmlCFDI.AtributoPago("Pagos", "Version", sboConsultaHeader.Fields.Item("VersionP").Value.ToString.Trim, True)

                    xmlCFDI.Totales(FormatoXML.AccionesNodo.Abrir)

                    xmlCFDI.AtributoPago("Totales", "TotalRetencionesIVA", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesImportes, sboConsultaHeader.Fields.Item("TotalRetencionesIVA").Value.ToString.Trim, sError), False, FormatoXML.TiposCampo.Numerico)
                    xmlCFDI.AtributoPago("Totales", "TotalRetencionesISR", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesImportes, sboConsultaHeader.Fields.Item("TotalRetencionesISR").Value.ToString.Trim, sError), False, FormatoXML.TiposCampo.Numerico)
                    xmlCFDI.AtributoPago("Totales", "TotalRetencionesIEPS", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesImportes, sboConsultaHeader.Fields.Item("TotalRetencionesIEPS").Value.ToString.Trim, sError), False, FormatoXML.TiposCampo.Numerico)
                    xmlCFDI.AtributoPago("Totales", "TotalTrasladosBaseIVA16", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesImportes, sboConsultaHeader.Fields.Item("TotalTrasladosBaseIVA16").Value.ToString.Trim, sError), False, FormatoXML.TiposCampo.Numerico)
                    If CDbl(sboConsultaHeader.Fields.Item("TotalTrasladosBaseIVA16").Value) > 0 Then
                        xmlCFDI.AtributoPago("Totales", "TotalTrasladosImpuestoIVA16", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesImportes, sboConsultaHeader.Fields.Item("TotalTrasladosImpuestoIVA16").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                    End If
                    xmlCFDI.AtributoPago("Totales", "TotalTrasladosBaseIVA8", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesImportes, sboConsultaHeader.Fields.Item("TotalTrasladosBaseIVA8").Value.ToString.Trim, sError), False, FormatoXML.TiposCampo.Numerico)
                    If CDbl(sboConsultaHeader.Fields.Item("TotalTrasladosBaseIVA8").Value) > 0 Then
                        xmlCFDI.AtributoPago("Totales", "TotalTrasladosImpuestoIVA8", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesImportes, sboConsultaHeader.Fields.Item("TotalTrasladosImpuestoIVA8").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                    End If
                    xmlCFDI.AtributoPago("Totales", "TotalTrasladosBaseIVA0", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesImportes, sboConsultaHeader.Fields.Item("TotalTrasladosBaseIVA0").Value.ToString.Trim, sError), False, FormatoXML.TiposCampo.Numerico)
                    If CDbl(sboConsultaHeader.Fields.Item("TotalTrasladosBaseIVA0").Value) > 0 Then
                        xmlCFDI.AtributoPago("Totales", "TotalTrasladosImpuestoIVA0", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesImportes, sboConsultaHeader.Fields.Item("TotalTrasladosImpuestoIVA0").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                    End If
                    xmlCFDI.AtributoPago("Totales", "TotalTrasladosBaseIVAExento", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesImportes, sboConsultaHeader.Fields.Item("TotalTrasladosBaseIVAExento").Value.ToString.Trim, sError), False, FormatoXML.TiposCampo.Numerico)
                    xmlCFDI.AtributoPago("Totales", "MontoTotalPagos", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesImportes, sboConsultaHeader.Fields.Item("MontoTotalPagos").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)

                    xmlCFDI.Totales(FormatoXML.AccionesNodo.Cerrar)

                    'Obtenemos los datos de Pago
                    sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_Pagos_Pago.sql")

                    sQuery.Value = sQuery.Value.Replace("@1", iDocEntry.ToString)

                    sboConsultaPago = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaPago.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    If sboConsultaPago.RecordCount = 0 Then
                        Throw New Exception("No se lograron obtener los datos del pago, contacte a desarrollo")
                    End If

                    sboConsultaPago.MoveFirst()

                    For iIndice1 = 0 To sboConsultaPago.RecordCount - 1
                        Dim BXP_INM_FOPA As String = sboConsultaPago.Fields.Item("FormaDePagoP").Value.ToString.Trim
                        xmlCFDI.Pago(FormatoXML.AccionesNodo.Abrir)

                        If Date.Now.Hour.ToString.Length = 1 Then
                            If Date.Now.Minute.ToString.Length = 1 Then
                                sFechaHora = String.Format("{0}T0{1}:0{2}:00", sboConsultaPago.Fields.Item("FechaPago").Value.ToString.Trim, Date.Now.Hour.ToString, Date.Now.Minute.ToString)
                            Else
                                sFechaHora = String.Format("{0}T0{1}:{2}:00", sboConsultaPago.Fields.Item("FechaPago").Value.ToString.Trim, Date.Now.Hour.ToString, Date.Now.Minute.ToString)
                            End If
                        Else
                            If Date.Now.Minute.ToString.Length = 1 Then
                                sFechaHora = String.Format("{0}T{1}:0{2}:00", sboConsultaPago.Fields.Item("FechaPago").Value.ToString.Trim, Date.Now.Hour.ToString, Date.Now.Minute.ToString)
                            Else
                                sFechaHora = String.Format("{0}T{1}:{2}:00", sboConsultaPago.Fields.Item("FechaPago").Value.ToString.Trim, Date.Now.Hour.ToString, Date.Now.Minute.ToString)
                            End If
                        End If

                        xmlCFDI.AtributoPago("Pago", "FechaPago", sFechaHora, True)
                        xmlCFDI.AtributoPago("Pago", "FormaDePagoP", sboConsultaPago.Fields.Item("FormaDePagoP").Value.ToString.Trim, True)

                        Dim vMonedaP As String = sboConsultaPago.Fields.Item("MonedaP").Value.ToString.Trim

                        xmlCFDI.AtributoPago("Pago", "MonedaP", sboConsultaPago.Fields.Item("MonedaP").Value.ToString.Trim, True)

                        If CDbl(sboConsultaPago.Fields.Item("TipoCambioP").Value.ToString.Trim) = 1 Then
                            xmlCFDI.AtributoPago("Pago", "TipoCambioP", "1", False, FormatoXML.TiposCampo.Numerico)
                        Else
                            If sboConsultaPago.Fields.Item("MonedaP").Value.ToString.Trim = "MXN" Then
                                xmlCFDI.AtributoPago("Pago", "TipoCambioP", "1", False, FormatoXML.TiposCampo.Numerico)
                            Else
                                xmlCFDI.AtributoPago("Pago", "TipoCambioP", Funciones.Genericas.ColocaDecimales_StrToStr(6, sboConsultaPago.Fields.Item("TipoCambioP").Value.ToString.Trim, sError), False, FormatoXML.TiposCampo.Numerico)
                            End If

                        End If

                        xmlCFDI.AtributoPago("Pago", "Monto", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesImportes, sboConsultaPago.Fields.Item("Monto").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                        xmlCFDI.AtributoPago("Pago", "NumOperacion", sboConsultaPago.Fields.Item("NumOperacion").Value.ToString.Trim)
                        'xmlCFDI.AtributoPago("Pago", "RfcEmisorCtaOrd", sboConsultaPago.Fields.Item("RfcEmisorCtaOrd").Value.ToString.Trim)
                        xmlCFDI.AtributoPago("Pago", "NomBancoOrdExt", sboConsultaPago.Fields.Item("NomBancoOrdExt").Value.ToString.Trim)
                        'xmlCFDI.AtributoPago("Pago", "CtaOrdenante", sboConsultaPago.Fields.Item("CtaOrdenante").Value.ToString.Trim)
                        'xmlCFDI.AtributoPago("Pago", "RfcEmisorCtaBen", sboConsultaPago.Fields.Item("RfcEmisorCtaBen").Value.ToString.Trim)
                        'xmlCFDI.AtributoPago("Pago", "CtaBeneficiario", sboConsultaPago.Fields.Item("CtaBeneficiario").Value.ToString.Trim)
                        xmlCFDI.AtributoPago("Pago", "TipoCadPago", sboConsultaPago.Fields.Item("TipoCadPago").Value.ToString.Trim)
                        xmlCFDI.AtributoPago("Pago", "CertPago", sboConsultaPago.Fields.Item("CertPago").Value.ToString.Trim)
                        xmlCFDI.AtributoPago("Pago", "CadPago", sboConsultaPago.Fields.Item("CadPago").Value.ToString.Trim)
                        xmlCFDI.AtributoPago("Pago", "SelloPago", sboConsultaPago.Fields.Item("SelloPago").Value.ToString.Trim)

                        'Obtenemos los datos de Documentos relacionados al pago
                        sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_Pagos_DocRel.sql")

                        sQuery.Value = sQuery.Value.Replace("@1", iDocEntry.ToString)
                        sQuery.Value = sQuery.Value.Replace("@2", BXP_INM_FOPA)

                        Funciones.Genericas.MostrarMensaje("Timbrando " + sQuery.Value, Variables.Globales.FormasMensajes.BarraEstado)

                        sboConsultaDoctoRelacionados = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                        sboConsultaDoctoRelacionados.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                        If sboConsultaDoctoRelacionados.RecordCount = 0 Then
                            Throw New Exception("No se lograron obtener los datos de documentos relacionados al pago, contacte a desarrollo")
                        End If

                        sboConsultaDoctoRelacionados.MoveFirst()

                        Dim ObjetoImpDR As String

                        'Dim BanObjetoImpDR As Boolean = False

                        For iIndice2 = 0 To sboConsultaDoctoRelacionados.RecordCount - 1
                            bNodoImpuestosDocPagoAbierto = False

                            xmlCFDI.DoctoRelacionado(FormatoXML.AccionesNodo.Abrir)

                            xmlCFDI.AtributoPago("DoctoRelacionado", "IdDocumento", sboConsultaDoctoRelacionados.Fields.Item("IdDocumento").Value.ToString.Trim, True)
                            xmlCFDI.AtributoPago("DoctoRelacionado", "Serie", sboConsultaDoctoRelacionados.Fields.Item("Serie").Value.ToString.Trim)
                            xmlCFDI.AtributoPago("DoctoRelacionado", "Folio", sboConsultaDoctoRelacionados.Fields.Item("Folio").Value.ToString.Trim)
                            xmlCFDI.AtributoPago("DoctoRelacionado", "MonedaDR", sboConsultaDoctoRelacionados.Fields.Item("MonedaDR").Value.ToString.Trim, True)

                            Funciones.Genericas.MostrarMensaje("vMonedaP " + vMonedaP.ToString.Trim, Variables.Globales.FormasMensajes.BarraEstado)
                            Funciones.Genericas.MostrarMensaje("MonedaDR " + sboConsultaDoctoRelacionados.Fields.Item("MonedaDR").Value.ToString.Trim, Variables.Globales.FormasMensajes.BarraEstado)

                            If vMonedaP.ToString.Trim = sboConsultaDoctoRelacionados.Fields.Item("MonedaDR").Value.ToString.Trim Then
                                xmlCFDI.AtributoPago("DoctoRelacionado", "EquivalenciaDR", 1, False, FormatoXML.TiposCampo.Numerico)
                            Else
                                If vMonedaP = "MXN" Or vMonedaP = "MXP" Then
                                    xmlCFDI.AtributoPago("DoctoRelacionado", "EquivalenciaDR", Funciones.Genericas.ColocaDecimales_StrToStr(10, 1 / sboConsultaDoctoRelacionados.Fields.Item("EquivalenciaDR").Value.ToString.Trim, sError), False, FormatoXML.TiposCampo.Numerico)
                                Else
                                    xmlCFDI.AtributoPago("DoctoRelacionado", "EquivalenciaDR", Funciones.Genericas.ColocaDecimales_StrToStr(10, sboConsultaDoctoRelacionados.Fields.Item("EquivalenciaDR").Value.ToString.Trim, sError), False, FormatoXML.TiposCampo.Numerico)
                                End If
                            End If
                            'xmlCFDI.AtributoPago("DoctoRelacionado", "EquivalenciaDR", sboConsultaDoctoRelacionados.Fields.Item("EquivalenciaDR").Value.ToString.Trim, False, FormatoXML.TiposCampo.Numerico)
                            xmlCFDI.AtributoPago("DoctoRelacionado", "NumParcialidad", CInt(sboConsultaDoctoRelacionados.Fields.Item("NumParcialidad").Value.ToString.Trim), True, FormatoXML.TiposCampo.Numerico)
                            xmlCFDI.AtributoPago("DoctoRelacionado", "ImpSaldoAnt", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesImportes, sboConsultaDoctoRelacionados.Fields.Item("ImpSaldoAnt").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                            xmlCFDI.AtributoPago("DoctoRelacionado", "ImpPagado", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesImportes, sboConsultaDoctoRelacionados.Fields.Item("ImpPagado").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                            xmlCFDI.AtributoPago("DoctoRelacionado", "ImpSaldoInsoluto", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesImportes, sboConsultaDoctoRelacionados.Fields.Item("ImpSaldoInsoluto").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                            xmlCFDI.AtributoPago("DoctoRelacionado", "ObjetoImpDR", sboConsultaDoctoRelacionados.Fields.Item("ObjetoImpDR").Value.ToString.Trim, True)

                            'xmlCFDI.AtributoPago("DoctoRelacionado", "ObjetoImpDR", "02", True)

                            ObjetoImpDR = sboConsultaDoctoRelacionados.Fields.Item("ObjetoImpDR").Value.ToString.Trim

                            'If Not BanObjetoImpDR = "01" Then
                            '    BanObjetoImpDR = True
                            'End If

                            Funciones.Genericas.MostrarMensaje("IdDocumento " + sboConsultaDoctoRelacionados.Fields.Item("IdDocumento").Value.ToString.Trim, Variables.Globales.FormasMensajes.BarraEstado)

                            'Obtenemos los datos de impuestos de retenciones de los documentos relacionados al pago
                            sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_Pagos_ImpDoc_PorDoc_PorTipoImp.sql")

                            Funciones.Genericas.MostrarMensaje("Pagos 1", Variables.Globales.FormasMensajes.BarraEstado)


                            sQuery.Value = sQuery.Value.Replace("@1", iDocEntry.ToString)

                            Funciones.Genericas.MostrarMensaje("Pagos 2", Variables.Globales.FormasMensajes.BarraEstado)

                            sQuery.Value = sQuery.Value.Replace("@2", sboConsultaDoctoRelacionados.Fields.Item("U_BXP_INM_IDDR").Value.ToString.Trim)

                            Funciones.Genericas.MostrarMensaje("Pagos 3", Variables.Globales.FormasMensajes.BarraEstado)

                            sQuery.Value = sQuery.Value.Replace("@3", "R")

                            Funciones.Genericas.MostrarMensaje("Pagos 4", Variables.Globales.FormasMensajes.BarraEstado)

                            sQuery.Value = sQuery.Value.Replace("@4", BXP_INM_FOPA)

                            Funciones.Genericas.MostrarMensaje("Pagos 5", Variables.Globales.FormasMensajes.BarraEstado)


                            sboConsultaImpDocRelacionadoAPago = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                            sboConsultaImpDocRelacionadoAPago.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                            Funciones.Genericas.MostrarMensaje("Pagos 2", Variables.Globales.FormasMensajes.BarraEstado)

                            If sboConsultaImpDocRelacionadoAPago.RecordCount <> 0 Then
                                xmlCFDI.ImpuestosDR(FormatoXML.AccionesNodo.Abrir)

                                bNodoImpuestosDocPagoAbierto = True

                                sboConsultaImpDocRelacionadoAPago.MoveFirst()

                                xmlCFDI.RetencionesDR(FormatoXML.AccionesNodo.Abrir)

                                Funciones.Genericas.MostrarMensaje("Pagos 3", Variables.Globales.FormasMensajes.BarraEstado)

                                For iIndice3 = 0 To sboConsultaImpDocRelacionadoAPago.RecordCount - 1
                                    xmlCFDI.RetencionDR(FormatoXML.AccionesNodo.Abrir)

                                    xmlCFDI.AtributoPago("RetencionDR", "BaseDR", Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaImpDocRelacionadoAPago.Fields.Item("BaseDR").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                                    xmlCFDI.AtributoPago("RetencionDR", "ImpuestoDR", sboConsultaImpDocRelacionadoAPago.Fields.Item("ImpuestoDR").Value.ToString.Trim, True)
                                    xmlCFDI.AtributoPago("RetencionDR", "TipoFactorDR", sboConsultaImpDocRelacionadoAPago.Fields.Item("TipoFactorDR").Value.ToString.Trim, True)

                                    If Not sboConsultaImpDocRelacionadoAPago.Fields.Item("TipoFactorDR").Value.ToString.Trim = "Exento" Then
                                        xmlCFDI.AtributoPago("RetencionDR", "TasaOCuotaDR", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesTasaCuota, sboConsultaImpDocRelacionadoAPago.Fields.Item("TasaOCuotaDR").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                                        xmlCFDI.AtributoPago("RetencionDR", "ImporteDR", Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaImpDocRelacionadoAPago.Fields.Item("ImporteDR").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                                    End If

                                    xmlCFDI.RetencionDR(FormatoXML.AccionesNodo.Cerrar)

                                    sboConsultaImpDocRelacionadoAPago.MoveNext()
                                Next

                                xmlCFDI.RetencionesDR(FormatoXML.AccionesNodo.Cerrar)
                            End If

                            Funciones.Genericas.MostrarMensaje("Pagos 4", Variables.Globales.FormasMensajes.BarraEstado)

                            'Obtenemos los datos de impuestos de traslado de los documentos relacionados al pago
                            sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_Pagos_ImpDoc_PorDoc_PorTipoImp.sql")

                            sQuery.Value = sQuery.Value.Replace("@1", iDocEntry.ToString)
                            sQuery.Value = sQuery.Value.Replace("@2", sboConsultaDoctoRelacionados.Fields.Item("U_BXP_INM_IDDR").Value.ToString.Trim)
                            sQuery.Value = sQuery.Value.Replace("@3", "T")
                            sQuery.Value = sQuery.Value.Replace("@4", BXP_INM_FOPA)

                            Funciones.Genericas.MostrarMensaje("iDocEntry " + iDocEntry.ToString, Variables.Globales.FormasMensajes.BarraEstado)
                            Funciones.Genericas.MostrarMensaje("VisOrder " + sboConsultaDoctoRelacionados.Fields.Item("VisOrder").Value.ToString.Trim, Variables.Globales.FormasMensajes.BarraEstado)
                            Funciones.Genericas.MostrarMensaje("PorTipoImp " + sQuery.Value, Variables.Globales.FormasMensajes.BarraEstado)

                            sboConsultaImpDocRelacionadoAPago = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                            sboConsultaImpDocRelacionadoAPago.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                            Funciones.Genericas.MostrarMensaje("Pagos 5", Variables.Globales.FormasMensajes.BarraEstado)

                            If sboConsultaImpDocRelacionadoAPago.RecordCount <> 0 Then
                                If Not bNodoImpuestosDocPagoAbierto Then
                                    Funciones.Genericas.MostrarMensaje("ImpuestosDR Abrir " + sQuery.Value, Variables.Globales.FormasMensajes.BarraEstado)

                                    xmlCFDI.ImpuestosDR(FormatoXML.AccionesNodo.Abrir)
                                End If

                                bNodoImpuestosDocPagoAbierto = True

                                sboConsultaImpDocRelacionadoAPago.MoveFirst()

                                xmlCFDI.TrasladosDR(FormatoXML.AccionesNodo.Abrir)

                                For iIndice3 = 0 To sboConsultaImpDocRelacionadoAPago.RecordCount - 1

                                    Funciones.Genericas.MostrarMensaje("Aqui ", Variables.Globales.FormasMensajes.BarraEstado)

                                    xmlCFDI.TrasladoDR(FormatoXML.AccionesNodo.Abrir)

                                    xmlCFDI.AtributoPago("TrasladoDR", "BaseDR", Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaImpDocRelacionadoAPago.Fields.Item("BaseDR").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                                    xmlCFDI.AtributoPago("TrasladoDR", "ImpuestoDR", sboConsultaImpDocRelacionadoAPago.Fields.Item("ImpuestoDR").Value.ToString.Trim, True)
                                    xmlCFDI.AtributoPago("TrasladoDR", "TipoFactorDR", sboConsultaImpDocRelacionadoAPago.Fields.Item("TipoFactorDR").Value.ToString.Trim, True)

                                    If Not sboConsultaImpDocRelacionadoAPago.Fields.Item("TipoFactorDR").Value = "Exento" Then
                                        xmlCFDI.AtributoPago("TrasladoDR", "TasaOCuotaDR", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesTasaCuota, sboConsultaImpDocRelacionadoAPago.Fields.Item("TasaOCuotaDR").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                                        If CDbl(sboConsultaImpDocRelacionadoAPago.Fields.Item("ImporteDR").Value) = 0 Then
                                            xmlCFDI.AtributoPago("TrasladoDR", "ImporteDR", Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaImpDocRelacionadoAPago.Fields.Item("ImporteDR").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                                        Else
                                            xmlCFDI.AtributoPago("TrasladoDR", "ImporteDR", Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaImpDocRelacionadoAPago.Fields.Item("ImporteDR").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                                        End If
                                    End If


                                    'xmlCFDI.AtributoPago("TrasladoDR", "ImporteDR", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesImportes, sboConsultaImpDocRelacionadoAPago.Fields.Item("ImporteDR").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)

                                    xmlCFDI.TrasladoDR(FormatoXML.AccionesNodo.Cerrar)

                                    sboConsultaImpDocRelacionadoAPago.MoveNext()
                                Next

                                xmlCFDI.TrasladosDR(FormatoXML.AccionesNodo.Cerrar)
                            End If

                            If bNodoImpuestosDocPagoAbierto Then
                                Funciones.Genericas.MostrarMensaje("Aqui 2", Variables.Globales.FormasMensajes.BarraEstado)

                                xmlCFDI.ImpuestosDR(FormatoXML.AccionesNodo.Cerrar)
                            End If

                            xmlCFDI.DoctoRelacionado(FormatoXML.AccionesNodo.Cerrar)

                            sboConsultaDoctoRelacionados.MoveNext()
                        Next

                        'Obtenemos los datos de Impuesto de retenciones pago
                        sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_Pagos_ImpPago_PorTipoImp.sql")

                        sQuery.Value = sQuery.Value.Replace("@1", iDocEntry.ToString)
                        sQuery.Value = sQuery.Value.Replace("@2", "R")
                        sQuery.Value = sQuery.Value.Replace("@4", BXP_INM_FOPA)

                        sboConsultaImpuestoP = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                        sboConsultaImpuestoP.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                        Funciones.Genericas.MostrarMensaje("PorTipoImp " + sQuery.Value, Variables.Globales.FormasMensajes.BarraEstado)

                        If sboConsultaImpuestoP.RecordCount <> 0 Then
                            xmlCFDI.ImpuestosP(FormatoXML.AccionesNodo.Abrir)

                            bNodoImpuestosPagoAbierto = True

                            sboConsultaImpuestoP.MoveFirst()

                            xmlCFDI.RetencionesP(FormatoXML.AccionesNodo.Abrir)

                            For iIndice2 = 0 To sboConsultaImpuestoP.RecordCount - 1
                                xmlCFDI.RetencionP(FormatoXML.AccionesNodo.Abrir)

                                xmlCFDI.AtributoPago("RetencionP", "ImpuestoP", sboConsultaImpuestoP.Fields.Item("ImpuestoP").Value.ToString.Trim, True)
                                xmlCFDI.AtributoPago("RetencionP", "ImporteP", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesImportes, sboConsultaImpuestoP.Fields.Item("ImporteP").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)

                                xmlCFDI.RetencionP(FormatoXML.AccionesNodo.Cerrar)

                                sboConsultaImpuestoP.MoveNext()
                            Next

                            xmlCFDI.RetencionesP(FormatoXML.AccionesNodo.Cerrar)
                        End If

                        'Obtenemos los datos de Impuesto de traslados pago
                        sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_Pagos_ImpPago_PorTipoImp.sql")

                        sQuery.Value = sQuery.Value.Replace("@1", iDocEntry.ToString)
                        sQuery.Value = sQuery.Value.Replace("@2", "T")
                        sQuery.Value = sQuery.Value.Replace("@4", BXP_INM_FOPA)


                        sboConsultaImpuestoP = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                        sboConsultaImpuestoP.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                        If sboConsultaImpuestoP.RecordCount <> 0 Then
                            If Not bNodoImpuestosPagoAbierto Then
                                xmlCFDI.ImpuestosP(FormatoXML.AccionesNodo.Abrir)

                                bNodoImpuestosPagoAbierto = True
                            End If

                            sboConsultaImpuestoP.MoveFirst()

                            xmlCFDI.TrasladosP(FormatoXML.AccionesNodo.Abrir)

                            For iIndice2 = 0 To sboConsultaImpuestoP.RecordCount - 1
                                xmlCFDI.TrasladoP(FormatoXML.AccionesNodo.Abrir)

                                Funciones.Genericas.MostrarMensaje("BaseP 1 - " + sboConsultaImpuestoP.Fields.Item("BaseP").Value.ToString.Trim, Variables.Globales.FormasMensajes.BarraEstado)
                                Funciones.Genericas.MostrarMensaje("BaseP 2 - " + Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesImportes, sboConsultaImpuestoP.Fields.Item("BaseP").Value.ToString.Trim, sError), Variables.Globales.FormasMensajes.BarraEstado)

                                xmlCFDI.AtributoPago("TrasladoP", "BaseP", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesImportes, sboConsultaImpuestoP.Fields.Item("BaseP").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                                xmlCFDI.AtributoPago("TrasladoP", "ImpuestoP", sboConsultaImpuestoP.Fields.Item("ImpuestoP").Value.ToString.Trim, True)
                                xmlCFDI.AtributoPago("TrasladoP", "TipoFactorP", sboConsultaImpuestoP.Fields.Item("TipoFactorP").Value.ToString.Trim, True)

                                If Not sboConsultaImpuestoP.Fields.Item("TipoFactorP").Value.ToString.Trim = "Exento" Then
                                    xmlCFDI.AtributoPago("TrasladoP", "TasaOCuotaP", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesTasaCuota, sboConsultaImpuestoP.Fields.Item("TasaOCuotaP").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                                    If CDbl(sboConsultaImpuestoP.Fields.Item("ImporteP").Value) = 0 Then
                                        xmlCFDI.AtributoPago("TrasladoP", "ImporteP", Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaImpuestoP.Fields.Item("ImporteP").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                                    Else
                                        xmlCFDI.AtributoPago("TrasladoP", "ImporteP", Funciones.Genericas.ColocaDecimales_StrToStr(iDecimalesImportes, sboConsultaImpuestoP.Fields.Item("ImporteP").Value.ToString.Trim, sError), True, FormatoXML.TiposCampo.Numerico)
                                    End If
                                End If

                                xmlCFDI.TrasladoP(FormatoXML.AccionesNodo.Cerrar)

                                sboConsultaImpuestoP.MoveNext()
                            Next

                            xmlCFDI.TrasladosP(FormatoXML.AccionesNodo.Cerrar)
                        End If

                        If bNodoImpuestosPagoAbierto Then
                            xmlCFDI.ImpuestosP(FormatoXML.AccionesNodo.Cerrar)
                        End If

                        xmlCFDI.Pago(FormatoXML.AccionesNodo.Cerrar)

                        sboConsultaPago.MoveNext()
                    Next

                    xmlCFDI.Pagos(FormatoXML.AccionesNodo.Cerrar)

                    xmlCFDI.Complemento(FormatoXML.AccionesNodo.Cerrar)
                End If

                'If sTipoComprobante = "T" Then

                Funciones.Genericas.MostrarMensaje("Donatoria", Variables.Globales.FormasMensajes.BarraEstado)

                Funciones.Genericas.MostrarMensaje("Donatoria - " + iDocEntryD.ToString, Variables.Globales.FormasMensajes.BarraEstado)
                Funciones.Genericas.MostrarMensaje("Donatoria - " + sTipo.ToString, Variables.Globales.FormasMensajes.BarraEstado)

                'Dim BXP_ADD_donat As New BXP_COM_DONAT

                'xmlCFDI = BXP_ADD_donat.integrateComplement(xmlCFDI, sTipo, iDocEntryD)

                Funciones.Genericas.MostrarMensaje("Carta Porte", Variables.Globales.FormasMensajes.BarraEstado)

                Dim BXP_ADD_CP As New BXP_COM_CartaPorte31

                xmlCFDI = BXP_ADD_CP.integrateComplement(xmlCFDI, iDocEntry, sTipo)



                'End If

                xmlCFDI.Comprobante(FormatoXML.AccionesNodo.Cerrar)

                'Guardamos el XML
                XMLDocumento = xmlCFDI.ObtenerXML

                If File.Exists(sDirectorioXML) Then
                    File.Delete(sDirectorioXML)
                End If

                XMLDocumento.Save(sDirectorioXML)

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje("Generando Error TimbrarCFDI XML - " + ex.Message, Variables.Globales.FormasMensajes.BarraEstado)
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                Return False
            Finally
                Funciones.Genericas.LiberaObjeto(sboForma)
                Funciones.Genericas.LiberaObjeto(sboConsultaHeader)
                Funciones.Genericas.LiberaObjeto(sboConsultaRelacionados)
                Funciones.Genericas.LiberaObjeto(sboConsultaConceptos)
                Funciones.Genericas.LiberaObjeto(sboConsultaImpuestosLinea)
                Funciones.Genericas.LiberaObjeto(sboConsultaImpuestosTotales)
                Funciones.Genericas.LiberaObjeto(sboConsultaImpuestos)
                Funciones.Genericas.LiberaObjeto(sboConsultaParteLinea)
                Funciones.Genericas.LiberaObjeto(sboConsultaPago)
                Funciones.Genericas.LiberaObjeto(sboConsultaDoctoRelacionados)
                Funciones.Genericas.LiberaObjeto(sboConsultaImpDocRelacionadoAPago)
                Funciones.Genericas.LiberaObjeto(sboConsultaImpuestoP)
            End Try
        End Function

        Private Function GenerarCadenaOriginal(ByRef xmlDocumento As XmlDocument, ByVal sRutaTemp As String, ByVal sDirectorioXML As String, ByRef sError As String) As Boolean

            Dim iIndice As Integer
            Dim sQuery As SupportLayer.ST.ConsultaSQL
            Dim sNumeroSerie As String
            Dim sConvertidorSerial As String = String.Empty
            Dim sNoCertificado As String
            Dim sCertificado As String
            Dim sNombreXSLT As String = "cadenaoriginal_4_0.xslt"
            Dim sContenidoXSLT As String
            Dim sCadenaOriginal As String
            Dim sSello As String
            Dim bLlavePrivadaBlob As Byte()
            Dim bArregloCadena() As Byte
            Dim eCodificacionXML As Encoding
            Dim eCodificacionCadena As UTF8Encoding
            Dim msMemoriaXML As MemoryStream
            Dim msMemoriaCadena As MemoryStream
            Dim msMemoriaSecuencia As MemoryStream
            Dim xwEscritorXML As XmlTextWriter
            Dim xwEscritorCadena As XmlTextWriter
            Dim swEscritorCopiaXSLT As StreamWriter
            Dim xsltCadena As Xsl.XslCompiledTransform
            Dim xpCaminoXML As XPath.XPathDocument
            Dim srLectorCadena As StreamReader
            Dim ctCertificado As System.Security.Cryptography.X509Certificates.X509Certificate2
            Dim sha2Encriptacion As System.Security.Cryptography.SHA256CryptoServiceProvider
            Dim rsa1 As System.Security.Cryptography.RSACryptoServiceProvider
            Dim rsa2 As System.Security.Cryptography.RSACryptoServiceProvider
            Dim sboConsulta As Recordset = Nothing

            Try
                Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 1", Variables.Globales.FormasMensajes.BarraEstado)

                'Recuperamos el certificado
                sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerInfoCertificado.sql")

                sboConsulta = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                sboConsulta.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                If sboConsulta.RecordCount = 0 Then
                    Throw New Exception("Error al obtener el directorio del certificado, contacte a desarrollo")
                End If

                Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 2", Variables.Globales.FormasMensajes.BarraEstado)
                Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal CERTIFICADO - " + sboConsulta.Fields.Item("CERTIFICADO").Value.ToString.Trim, Variables.Globales.FormasMensajes.BarraEstado)
                Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal PASSWORD - " + sboConsulta.Fields.Item("PASSWORD").Value.ToString.Trim, Variables.Globales.FormasMensajes.BarraEstado)

                ctCertificado = New Security.Cryptography.X509Certificates.X509Certificate2(sboConsulta.Fields.Item("CERTIFICADO").Value.ToString.Trim, sboConsulta.Fields.Item("PASSWORD").Value.ToString.Trim, Security.Cryptography.X509Certificates.X509KeyStorageFlags.Exportable)

                Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 3", Variables.Globales.FormasMensajes.BarraEstado)

                'Recuperamos el NoCertificado
                sNumeroSerie = ctCertificado.GetSerialNumberString

                Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 4", Variables.Globales.FormasMensajes.BarraEstado)

                For iIndice = 0 To sNumeroSerie.Length
                    If iIndice Mod 2 = 1 Then
                        sConvertidorSerial += sNumeroSerie(iIndice)
                    End If
                Next

                'Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 5", Variables.Globales.FormasMensajes.BarraEstado)

                sNoCertificado = sConvertidorSerial

                'Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 6", Variables.Globales.FormasMensajes.BarraEstado)

                'Obtenemos el certificado
                sCertificado = System.Convert.ToBase64String(ctCertificado.Export(Security.Cryptography.X509Certificates.X509ContentType.Cert))

                'Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 7", Variables.Globales.FormasMensajes.BarraEstado)

                'Generamos la cadena original para obtener el sello
                sContenidoXSLT = Funciones.Genericas.LeerEmbebido(sNombreXSLT)

                'Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 8", Variables.Globales.FormasMensajes.BarraEstado)

                If File.Exists(String.Format("{0}\{1}", sRutaTemp, sNombreXSLT)) Then
                    File.Delete(String.Format("{0}\{1}", sRutaTemp, sNombreXSLT))
                End If

                'Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 9", Variables.Globales.FormasMensajes.BarraEstado)

                swEscritorCopiaXSLT = File.CreateText(String.Format("{0}\{1}", sRutaTemp, sNombreXSLT))
                swEscritorCopiaXSLT.Write(sContenidoXSLT)
                swEscritorCopiaXSLT.Close()

                'Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 10", Variables.Globales.FormasMensajes.BarraEstado)

                Dim PathAplication As String = Replace(IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().GetName().CodeBase), "file:\", "")

                Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal Path - " + PathAplication, Variables.Globales.FormasMensajes.BarraEstado)

                xsltCadena = New Xsl.XslCompiledTransform()
                'xsltCadena.Load(String.Format("{0}\{1}", "C:\Program Files\sap\SAP Business One\AddOns\BXP\BXP_InvoiceManager_CP_07\X64Client\XSLT", sNombreXSLT))
                xsltCadena.Load(String.Format("{0}\{1}", PathAplication + "\XSLT", sNombreXSLT))

                'Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 11", Variables.Globales.FormasMensajes.BarraEstado)

                msMemoriaXML = New MemoryStream
                eCodificacionXML = New UTF8Encoding(False)
                xwEscritorXML = New XmlTextWriter(msMemoriaXML, eCodificacionXML)

                'Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 12", Variables.Globales.FormasMensajes.BarraEstado)


                Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal sNoCertificado " + sNoCertificado, Variables.Globales.FormasMensajes.BarraEstado)
                'Agregamos el NoCertificado
                xmlDocumento.GetElementsByTagName("Comprobante", "http://www.sat.gob.mx/cfd/4")(0).Attributes("NoCertificado").Value = sNoCertificado

                'Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 13", Variables.Globales.FormasMensajes.BarraEstado)

                xmlDocumento.Save(xwEscritorXML)

                'Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 14", Variables.Globales.FormasMensajes.BarraEstado)

                msMemoriaXML.Position = 0

                'Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 15", Variables.Globales.FormasMensajes.BarraEstado)

                xpCaminoXML = New XPath.XPathDocument(msMemoriaXML)
                msMemoriaCadena = New MemoryStream()
                xwEscritorCadena = New XmlTextWriter(msMemoriaCadena, eCodificacionXML)

                'Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 16", Variables.Globales.FormasMensajes.BarraEstado)

                xsltCadena.Transform(xpCaminoXML, xwEscritorCadena)

                'Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 17", Variables.Globales.FormasMensajes.BarraEstado)

                msMemoriaCadena.Position = 0

                'Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 18", Variables.Globales.FormasMensajes.BarraEstado)

                rsa2 = TryCast(ctCertificado.PrivateKey, Security.Cryptography.RSACryptoServiceProvider)

                'Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 19", Variables.Globales.FormasMensajes.BarraEstado)

                bLlavePrivadaBlob = rsa2.ExportCspBlob(True)

                'Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 20", Variables.Globales.FormasMensajes.BarraEstado)

                rsa1 = New Security.Cryptography.RSACryptoServiceProvider
                rsa1.ImportCspBlob(bLlavePrivadaBlob)

                'Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 21", Variables.Globales.FormasMensajes.BarraEstado)

                srLectorCadena = New StreamReader(msMemoriaCadena)

                'Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 22", Variables.Globales.FormasMensajes.BarraEstado)

                sCadenaOriginal = srLectorCadena.ReadToEnd

                'Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 23", Variables.Globales.FormasMensajes.BarraEstado)

                sCadenaOriginal = sCadenaOriginal.Replace("&amp;", "&")
                sCadenaOriginal = sCadenaOriginal.Replace("&quot;", """")
                sCadenaOriginal = sCadenaOriginal.Replace("&apos;", "'")
                sCadenaOriginal = sCadenaOriginal.Replace("&lt;", "<")
                sCadenaOriginal = sCadenaOriginal.Replace("&gt;", ">")

                'Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 24", Variables.Globales.FormasMensajes.BarraEstado)

                eCodificacionCadena = New UTF8Encoding

                'Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 25", Variables.Globales.FormasMensajes.BarraEstado)

                bArregloCadena = eCodificacionCadena.GetBytes(sCadenaOriginal)

                Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 26", Variables.Globales.FormasMensajes.BarraEstado)

                msMemoriaSecuencia = New MemoryStream

                Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 27", Variables.Globales.FormasMensajes.BarraEstado)

                msMemoriaSecuencia.Write(bArregloCadena, 0, bArregloCadena.Length)

                Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 28", Variables.Globales.FormasMensajes.BarraEstado)

                sha2Encriptacion = New Security.Cryptography.SHA256CryptoServiceProvider

                Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 29", Variables.Globales.FormasMensajes.BarraEstado)

                sSello = Convert.ToBase64String(rsa1.SignData(msMemoriaSecuencia.ToArray(), sha2Encriptacion))

                Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 30", Variables.Globales.FormasMensajes.BarraEstado)

                'Agregamos los datos del certificado y sello
                xmlDocumento.GetElementsByTagName("Comprobante", "http://www.sat.gob.mx/cfd/4")(0).Attributes("Certificado").Value = sCertificado
                xmlDocumento.GetElementsByTagName("Comprobante", "http://www.sat.gob.mx/cfd/4")(0).Attributes("Sello").Value = sSello

                Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 31", Variables.Globales.FormasMensajes.BarraEstado)

                If File.Exists(sDirectorioXML) Then
                    File.Delete(sDirectorioXML)
                End If

                Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 32", Variables.Globales.FormasMensajes.BarraEstado)

                xmlDocumento.Save(sDirectorioXML)

                Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal 33", Variables.Globales.FormasMensajes.BarraEstado)

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje("GenerarCadenaOriginal Error - " + ex.Message, Variables.Globales.FormasMensajes.BarraEstado)
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                Return False
            Finally
                Funciones.Genericas.LiberaObjeto(sboConsulta)
            End Try
        End Function

        Private Function TimbrarDocumento(ByVal sPAC As String, ByVal sModo As String, ByRef xmlDocumento As XmlDocument, ByVal sDirectorioXMLTemp As String, ByVal sDirectorioXML As String, ByRef sError As String) As Boolean

            Dim sQuery As SupportLayer.ST.ConsultaSQL
            Dim sUsuarioPAC As String
            Dim sPasswordPAC As String
            Dim sboConsulta As Recordset = Nothing

            Try
                Funciones.Genericas.MostrarMensaje("Timbrando XML...", Variables.Globales.FormasMensajes.BarraEstado)

                Funciones.Genericas.MostrarMensaje("Timbrando " + xmlDocumento.InnerXml, Variables.Globales.FormasMensajes.BarraEstado)

                'Recuperamos credenciales
                sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCredencialesPAC.sql")

                Funciones.Genericas.MostrarMensaje("Timbrando 1 ", Variables.Globales.FormasMensajes.BarraEstado)

                sboConsulta = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                sboConsulta.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                Funciones.Genericas.MostrarMensaje("Timbrando 2 ", Variables.Globales.FormasMensajes.BarraEstado)

                If sboConsulta.RecordCount = 0 Then
                    Throw New Exception("No se lograron obtener las credenciales del PAC, contacte a desarrollo")
                End If

                Funciones.Genericas.MostrarMensaje("Timbrando 3 ", Variables.Globales.FormasMensajes.BarraEstado)

                sUsuarioPAC = sboConsulta.Fields.Item("USUARIO").Value.ToString.Trim
                sPasswordPAC = sboConsulta.Fields.Item("PASSWORD").Value.ToString.Trim

                Funciones.Genericas.MostrarMensaje("Timbrando sUsuarioPAC " + sUsuarioPAC, Variables.Globales.FormasMensajes.BarraEstado)
                Funciones.Genericas.MostrarMensaje("Timbrando sPasswordPAC " + sPasswordPAC, Variables.Globales.FormasMensajes.BarraEstado)

                If sUsuarioPAC = String.Empty Then
                    sError = "No se a configurado el usuario para accesar al PAC, ingresarlo en la ventana de configuraciones del Invoice Manager"

                    Return False
                End If

                Funciones.Genericas.MostrarMensaje("Timbrando 4 ", Variables.Globales.FormasMensajes.BarraEstado)

                If sPasswordPAC = String.Empty Then
                    sError = "No se a configurado el password para accesar al PAC, ingresarlo en la ventana de configuraciones del Invoice Manager"

                    Return False
                End If

                Funciones.Genericas.MostrarMensaje("Timbrando 5 ", Variables.Globales.FormasMensajes.BarraEstado)

                'Dependiendo del PAC corremos el proceso
                Select Case sPAC
                    Case "EDICOM"

                        Funciones.Genericas.MostrarMensaje("Timbrando 6 ", Variables.Globales.FormasMensajes.BarraEstado)

                        Funciones.Genericas.MostrarMensaje("Timbrando sUsuarioPAC - " + sUsuarioPAC, Variables.Globales.FormasMensajes.BarraEstado)
                        Funciones.Genericas.MostrarMensaje("Timbrando sPasswordPAC - " + sPasswordPAC, Variables.Globales.FormasMensajes.BarraEstado)

                        If Not TimbradoEDICOM(sUsuarioPAC, sPasswordPAC, sModo, sDirectorioXMLTemp, sDirectorioXML, sError) Then
                            Funciones.Genericas.MostrarMensaje("Timbrando sDirectorioXMLTemp " + sDirectorioXMLTemp, Variables.Globales.FormasMensajes.BarraEstado)
                            Funciones.Genericas.MostrarMensaje("Timbrando sDirectorioXML " + sDirectorioXML, Variables.Globales.FormasMensajes.BarraEstado)
                            Funciones.Genericas.MostrarMensaje("Timbrando sError " + sError, Variables.Globales.FormasMensajes.BarraEstado)
                            Return False
                        End If

                        Funciones.Genericas.MostrarMensaje("Timbrando 7 ", Variables.Globales.FormasMensajes.BarraEstado)
                    Case Else
                        Throw New Exception(String.Format("El PAC {0} no esta implementado en esta versión, contacte a su proovedor para solicitar la implementación", sPAC))
                End Select

                Funciones.Genericas.MostrarMensaje("Timbrando 8 ", Variables.Globales.FormasMensajes.BarraEstado)

                Return True
            Catch ex As Exception

                Funciones.Genericas.MostrarMensaje("Timbrando 9 ", Variables.Globales.FormasMensajes.BarraEstado)

                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                    Funciones.Genericas.MostrarMensaje("Timbrando 10 ", Variables.Globales.FormasMensajes.BarraEstado)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                    Funciones.Genericas.MostrarMensaje("Timbrando 11 ", Variables.Globales.FormasMensajes.BarraEstado)
                End If



                Return False
            Finally
                Funciones.Genericas.LiberaObjeto(sboConsulta)
            End Try
        End Function



        Private Function TimbradoEDICOM(ByVal sUsuario As String, ByVal sPassword As String, ByVal sModo As String, ByVal sDirectorioXMLTemp As String, ByVal sDirectorioXMLTimbrado As String, ByRef sError As String) As Boolean

            Try
                Select Case sModo
                    Case "T"

                        Funciones.Genericas.MostrarMensaje("TimbradoEDICOM 1 ", Variables.Globales.FormasMensajes.BarraEstado)

                        Dim oEDICOM As TimbradorCFDi32.TimbradoCFDi32Test

                        oEDICOM = New TimbradorCFDi32.TimbradoCFDi32Test

                        Funciones.Genericas.MostrarMensaje("TimbradoEDICOM 2 ", Variables.Globales.FormasMensajes.BarraEstado)

                        'Nos conectamos al PAC EDICOM

                        oEDICOM.openConnection(sUsuario, sPassword)

                        Funciones.Genericas.MostrarMensaje("TimbradoEDICOM 3 ", Variables.Globales.FormasMensajes.BarraEstado)

                        If Not oEDICOM.isConnected Then

                            Funciones.Genericas.MostrarMensaje("TimbradoEDICOM 4 ", Variables.Globales.FormasMensajes.BarraEstado)

                            sError = "No se logro realizar la coexión con EDICOM, valide las credenciales, si persiste el problema, contacte a soporte"

                            Return False
                        End If

                        Funciones.Genericas.MostrarMensaje("TimbradoEDICOM 5 ", Variables.Globales.FormasMensajes.BarraEstado)

                        Funciones.Genericas.MostrarMensaje("TimbradoEDICOM 5 sDirectorioXMLTemp - " + sDirectorioXMLTemp, Variables.Globales.FormasMensajes.BarraEstado)
                        Funciones.Genericas.MostrarMensaje("TimbradoEDICOM 5 sDirectorioXMLTimbrado - " + sDirectorioXMLTimbrado, Variables.Globales.FormasMensajes.BarraEstado)

                        'Agregamos los parámetros
                        oEDICOM.SourceXMLPath = sDirectorioXMLTemp
                        oEDICOM.TargetXMLPath = sDirectorioXMLTimbrado

                        'Validamos tratado de parámetros
                        If oEDICOM.ProcessError Then

                            Funciones.Genericas.MostrarMensaje("TimbradoEDICOM 6 ", Variables.Globales.FormasMensajes.BarraEstado)

                            Funciones.Genericas.MostrarMensaje("TimbradoEDICOM 6 " + oEDICOM.ResultMessage, Variables.Globales.FormasMensajes.BarraEstado)
                            sError = String.Format("Error dll EDICOM al pasar parametros - {0}", oEDICOM.ResultMessage)

                            Return False
                        End If

                        Funciones.Genericas.MostrarMensaje("TimbradoEDICOM 7 ", Variables.Globales.FormasMensajes.BarraEstado)

                        oEDICOM.PreserveXMLWhiteSpace = False

                        'Mandamos timbrar

                        Funciones.Genericas.MostrarMensaje("TimbradoEDICOM 8 ", Variables.Globales.FormasMensajes.BarraEstado)

                        oEDICOM.certifyDocument()

                        Funciones.Genericas.MostrarMensaje("TimbradoEDICOM 9 ", Variables.Globales.FormasMensajes.BarraEstado)

                        'Validamos respuesta
                        If oEDICOM.ProcessError Then

                            Funciones.Genericas.MostrarMensaje("TimbradoEDICOM 10 ", Variables.Globales.FormasMensajes.BarraEstado)

                            Funciones.Genericas.MostrarMensaje("TimbradoEDICOM 10 " + oEDICOM.ResultMessage, Variables.Globales.FormasMensajes.BarraEstado)

                            sError = String.Format("Error dll EDICOM  durante timbrado - {0}", oEDICOM.ResultMessage)

                            Return False
                        End If
                    Case "P"
                        Dim oEDICOM As TimbradorCFDi32.TimbradoCFDi32

                        oEDICOM = New TimbradorCFDi32.TimbradoCFDi32

                        'Nos conectamos al PAC EDICOM
                        oEDICOM.openConnection(sUsuario, sPassword)

                        If Not oEDICOM.isConnected Then
                            sError = "No se logro realizar la coexión con EDICOM, valide las credenciales, si persiste el problema, contacte a soporte"

                            Return False
                        End If

                        'Agregamos los parámetros
                        oEDICOM.SourceXMLPath = sDirectorioXMLTemp
                        oEDICOM.TargetXMLPath = sDirectorioXMLTimbrado

                        'Validamos tratado de parámetros
                        If oEDICOM.ProcessError Then
                            sError = String.Format("Error dll EDICOM al pasar parametros - {0}", oEDICOM.ResultMessage)

                            Return False
                        End If

                        oEDICOM.PreserveXMLWhiteSpace = False

                        'Mandamos timbrar
                        oEDICOM.certifyDocument()

                        'Validamos respuesta
                        If oEDICOM.ProcessError Then
                            sError = String.Format("Error dll EDICOM  durante timbrado - {0}", oEDICOM.ResultMessage)

                            Return False
                        End If
                End Select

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

        Private Function VerificarEDICOM(ByVal sModo As String, ByVal UUID As String, ByVal RfcE As String, ByVal RfcR As String, ByVal Total As Double) As Boolean

            Try

                Dim querySend As String
                querySend = "?re=" + RfcE + "&rr=" + RfcR + "&tt=" + Total.ToString.Trim + "&id=" + UUID

                Funciones.Genericas.MostrarMensaje("VerificarEstatus - querySend: " + querySend, Variables.Globales.FormasMensajes.BarraEstado)

                Dim oConsulta As ConsultaCFDIService.ConsultaCFDIService = New ConsultaCFDIService.ConsultaCFDIService

                Dim oAcuse As ConsultaCFDIService.Acuse = New ConsultaCFDIService.Acuse

                oAcuse = oConsulta.Consulta(querySend)

                Funciones.Genericas.MostrarMensaje("VerificarEstatus - Estado: " + oAcuse.Estado.ToLower, Variables.Globales.FormasMensajes.BarraEstado)

                Funciones.Genericas.MostrarMensaje("VerificarEstatus - Codigo: " + oAcuse.CodigoEstatus + " Estado: " + oAcuse.Estado, Variables.Globales.FormasMensajes.BarraEstado)
                'Funciones.Genericas.MostrarMensaje("VerificarEstatus - EsCancelable: " + oAcuse.EsCancelable + " Estatus Cancelacion: " + oAcuse.EstatusCancelacion, Variables.Globales.FormasMensajes.BarraEstado)

                Return True
            Catch ex As Exception
                Return False
            End Try
        End Function


        Private Function ActualizaDatosAddenda(ByVal sRuta As String, ByVal bVentanaCargada As Boolean, ByVal sFormaUID As String, ByRef sError As String) As Boolean

            Dim iIndice As Integer
            Dim sboDataArchivos As DBDataSource = Nothing
            Dim sboForma As Form = Nothing
            Dim sboServicioCmpn As CompanyService = Nothing
            Dim sboServicioGnrl As GeneralService = Nothing
            Dim sboData As GeneralData = Nothing
            Dim sboDataHijas As GeneralDataCollection = Nothing
            Dim sboDataHija As GeneralData = Nothing
            Dim sboParametrosGnrls As GeneralDataParams = Nothing

            Try
                'Funciones.Genericas.MostrarMensaje("Guardando registro del PDF generado en UDO CFDI...", Variables.Globales.FormasMensajes.BarraEstado)

                If bVentanaCargada Then
                    'Recuperamos la forma
                    sboForma = Variables.Globales.UI_API.Forms.Item(sFormaUID)

                    'Actualizamos la tabla de archivos con el PDF
                    sboDataArchivos = sboForma.DataSources.DBDataSources.Item("@BXP_INM_CFDI_ARCHVS")

                    For iIndice = 0 To sboDataArchivos.Size - 1
                        If sboDataArchivos.GetValue("U_BXP_INM_TIPO", iIndice) = "ADD" Then
                            Return True
                        End If
                    Next

                    iIndice = sboDataArchivos.Size

                    sboDataArchivos.InsertRecord(iIndice)

                    sboDataArchivos.SetValue("U_BXP_INM_TIPO", iIndice, "ADD")
                    sboDataArchivos.SetValue("U_BXP_INM_DIRE", iIndice, sRuta)
                    sboDataArchivos.SetValue("U_BXP_INM_NOMB", iIndice, sRuta)

                    CType(sboForma.Items.Item("mtArchiv").Specific, Matrix).LoadFromDataSource()

                    'En teoría el form en automático se ponga en modo update, si no lo esta lo mandamos
                    If sboForma.Mode <> BoFormMode.fm_UPDATE_MODE Then
                        sboForma.Mode = BoFormMode.fm_UPDATE_MODE
                    End If

                    'Mandamos actualizar
                    sboForma.Items.Item("1").Click(BoCellClickType.ct_Regular)
                Else
                    'Obtenemos el company service
                    sboServicioCmpn = Variables.Globales.DI_API.GetCompanyService()

                    'Obtenemos el UDO mediante el Code
                    sboServicioGnrl = sboServicioCmpn.GetGeneralService("BXP_INM_CFDI_HEADER")

                    'Inicializamos parametros para buscar el registro
                    sboParametrosGnrls = sboServicioGnrl.GetDataInterface(GeneralServiceDataInterfaces.gsGeneralDataParams)
                    sboParametrosGnrls.SetProperty("DocEntry", iDocEntryCFDI)

                    'Obtenemos el registro
                    sboData = sboServicioGnrl.GetByParams(sboParametrosGnrls)

                    If Not IsNothing(sboData) Then
                        'Actualizamos la tabla de archivos con el PDF
                        sboDataHijas = sboData.Child("BXP_INM_CFDI_ARCHVS")

                        sboDataHija = sboDataHijas.Add()

                        sboDataHija.SetProperty("U_BXP_INM_TIPO", "ADD")
                        sboDataHija.SetProperty("U_BXP_INM_DIRE", sRuta)
                        sboDataHija.SetProperty("U_BXP_INM_NOMB", sRuta)

                        sboServicioGnrl.Update(sboData)
                    Else
                        Throw New Exception("Ocurrió un error al obtener el registro del CFDI, contacte a desarrollo")
                    End If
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
                Funciones.Genericas.LiberaObjeto(sboDataArchivos)
                Funciones.Genericas.LiberaObjeto(sboForma)
                Funciones.Genericas.LiberaObjeto(sboServicioCmpn)
                Funciones.Genericas.LiberaObjeto(sboServicioGnrl)
                Funciones.Genericas.LiberaObjeto(sboData)
                Funciones.Genericas.LiberaObjeto(sboDataHijas)
                Funciones.Genericas.LiberaObjeto(sboDataHija)
                Funciones.Genericas.LiberaObjeto(sboParametrosGnrls)
            End Try
        End Function


        Private Function ActualizaDatosTimbradoCFDI(ByVal sDirectorioXML As String, ByVal sNombreXML As String, ByVal bVentanaCargada As Boolean, ByVal sFormaUID As String, ByRef sError As String) As Boolean

            Dim iIndice As Integer
            Dim sFecha As String
            Dim sHora As String
            Dim sAux As String
            Dim dFecha As DateTime
            Dim xmlCFDI As XmlDocument
            Dim sboDataArchivos As DBDataSource = Nothing
            Dim sboForma As Form = Nothing
            Dim sboServicioCmpn As CompanyService = Nothing
            Dim sboServicioGnrl As GeneralService = Nothing
            Dim sboData As GeneralData = Nothing
            Dim sboDataHijas As GeneralDataCollection = Nothing
            Dim sboDataHija As GeneralData = Nothing
            Dim sboParametrosGnrls As GeneralDataParams = Nothing

            Try
                Funciones.Genericas.MostrarMensaje("Guardando datos del timbre en UDO CFDI...", Variables.Globales.FormasMensajes.BarraEstado)

                'Recuperamos el XML timbrado
                xmlCFDI = New XmlDocument

                xmlCFDI.Load(sDirectorioXML)

                If bVentanaCargada Then
                    'Recuperamos la forma
                    sboForma = Variables.Globales.UI_API.Forms.Item(sFormaUID)

                    'Actualizamos el estado del documento a timbrado y eliminamos posibles mensajes de error anteriores
                    CType(sboForma.Items.Item("etError").Specific, EditText).Value = String.Empty
                    CType(sboForma.Items.Item("cbEstado").Specific, ComboBox).Select("T", BoSearchKey.psk_ByValue)

                    'Actualizamos los datos fiscales generados en el timbrado
                    CType(sboForma.Items.Item("etsCertDig").Specific, EditText).Value = xmlCFDI.GetElementsByTagName("Comprobante", "http://www.sat.gob.mx/cfd/4")(0).Attributes("NoCertificado").Value.Trim
                    CType(sboForma.Items.Item("etCertDig").Specific, EditText).Value = xmlCFDI.GetElementsByTagName("Comprobante", "http://www.sat.gob.mx/cfd/4")(0).Attributes("Certificado").Value.Trim
                    CType(sboForma.Items.Item("etSelloDig").Specific, EditText).Value = xmlCFDI.GetElementsByTagName("Comprobante", "http://www.sat.gob.mx/cfd/4")(0).Attributes("Sello").Value.Trim

                    sAux = xmlCFDI.GetElementsByTagName("TimbreFiscalDigital", "http://www.sat.gob.mx/TimbreFiscalDigital")(0).Attributes("FechaTimbrado").Value.Trim

                    sFecha = sAux.Substring(0, sAux.IndexOf("T"))

                    sFecha = sFecha.Replace("-", String.Empty)

                    CType(sboForma.Items.Item("etFechaTim").Specific, EditText).Value = sFecha

                    sHora = sAux.Substring(sAux.IndexOf("T") + 1, 5)
                    sHora = sHora.Replace(":", String.Empty)

                    CType(sboForma.Items.Item("etHoraTim").Specific, EditText).Value = sHora

                    CType(sboForma.Items.Item("etCertSAT").Specific, EditText).Value = xmlCFDI.GetElementsByTagName("TimbreFiscalDigital", "http://www.sat.gob.mx/TimbreFiscalDigital")(0).Attributes("NoCertificadoSAT").Value.Trim
                    CType(sboForma.Items.Item("etSelloSAT").Specific, EditText).Value = xmlCFDI.GetElementsByTagName("TimbreFiscalDigital", "http://www.sat.gob.mx/TimbreFiscalDigital")(0).Attributes("SelloSAT").Value.Trim
                    CType(sboForma.Items.Item("etUUID").Specific, EditText).Value = xmlCFDI.GetElementsByTagName("TimbreFiscalDigital", "http://www.sat.gob.mx/TimbreFiscalDigital")(0).Attributes("UUID").Value.Trim

                    'Actualizamos la tabla de archivos con el XML
                    sboDataArchivos = sboForma.DataSources.DBDataSources.Item("@BXP_INM_CFDI_ARCHVS")

                    iIndice = sboDataArchivos.Size - 1

                    sboDataArchivos.SetValue("U_BXP_INM_TIPO", iIndice, "XML")
                    sboDataArchivos.SetValue("U_BXP_INM_DIRE", iIndice, sDirectorioXML)
                    sboDataArchivos.SetValue("U_BXP_INM_NOMB", iIndice, sNombreXML)

                    CType(sboForma.Items.Item("mtArchiv").Specific, Matrix).LoadFromDataSource()

                    'En teoría el form en automático se ponga en modo update, si no lo esta lo mandamos
                    If sboForma.Mode <> BoFormMode.fm_UPDATE_MODE Then
                        sboForma.Mode = BoFormMode.fm_UPDATE_MODE
                    End If

                    'Mandamos actualizar
                    sboForma.Items.Item("1").Click(BoCellClickType.ct_Regular)
                Else
                    'Obtenemos el company service
                    sboServicioCmpn = Variables.Globales.DI_API.GetCompanyService()

                    'Obtenemos el UDO mediante el Code
                    sboServicioGnrl = sboServicioCmpn.GetGeneralService("BXP_INM_CFDI_HEADER")

                    'Inicializamos parametros para buscar el registro
                    sboParametrosGnrls = sboServicioGnrl.GetDataInterface(GeneralServiceDataInterfaces.gsGeneralDataParams)
                    sboParametrosGnrls.SetProperty("DocEntry", iDocEntryCFDI)

                    'Obtenemos el registro
                    sboData = sboServicioGnrl.GetByParams(sboParametrosGnrls)

                    If Not IsNothing(sboData) Then
                        'Actualizamos el registro del estado del documento a timbrado y eliminamos posibles mensajes de error anteriores
                        sboData.SetProperty("U_BXP_INM_ERRO", String.Empty)
                        sboData.SetProperty("U_BXP_INM_EDOC", "T")

                        'Actualizamos el registro de los datos fiscales generados en el timbrado
                        sboData.SetProperty("U_BXP_INM_NCER", xmlCFDI.GetElementsByTagName("Comprobante", "http://www.sat.gob.mx/cfd/4")(0).Attributes("NoCertificado").Value.Trim)
                        sboData.SetProperty("U_BXP_INM_CERT", xmlCFDI.GetElementsByTagName("Comprobante", "http://www.sat.gob.mx/cfd/4")(0).Attributes("Certificado").Value.Trim)
                        sboData.SetProperty("U_BXP_INM_SLLO", xmlCFDI.GetElementsByTagName("Comprobante", "http://www.sat.gob.mx/cfd/4")(0).Attributes("Sello").Value.Trim)

                        sAux = xmlCFDI.GetElementsByTagName("TimbreFiscalDigital", "http://www.sat.gob.mx/TimbreFiscalDigital")(0).Attributes("FechaTimbrado").Value.Trim

                        sFecha = sAux.Substring(0, sAux.IndexOf("T"))

                        sboData.SetProperty("U_BXP_INM_FCHT", sFecha)

                        sHora = sAux.Substring(sAux.IndexOf("T") + 1, 5)
                        sHora = sHora.Replace(":", String.Empty)

                        dFecha = DateTime.Today.Date
                        dFecha = dFecha.AddHours(sHora.Substring(0, 2))
                        dFecha = dFecha.AddMinutes(sHora.Substring(2, 2))

                        sboData.SetProperty("U_BXP_INM_HRAT", dFecha)

                        sboData.SetProperty("U_BXP_INM_CSAT", xmlCFDI.GetElementsByTagName("TimbreFiscalDigital", "http://www.sat.gob.mx/TimbreFiscalDigital")(0).Attributes("NoCertificadoSAT").Value.Trim)
                        sboData.SetProperty("U_BXP_INM_SSAT", xmlCFDI.GetElementsByTagName("TimbreFiscalDigital", "http://www.sat.gob.mx/TimbreFiscalDigital")(0).Attributes("SelloSAT").Value.Trim)
                        sboData.SetProperty("U_BXP_INM_UUID", xmlCFDI.GetElementsByTagName("TimbreFiscalDigital", "http://www.sat.gob.mx/TimbreFiscalDigital")(0).Attributes("UUID").Value.Trim)

                        'Actualizamos la tabla de archivos con el XML
                        sboDataHijas = sboData.Child("BXP_INM_CFDI_ARCHVS")

                        sboDataHija = sboDataHijas.Add()

                        sboDataHija.SetProperty("U_BXP_INM_TIPO", "XML")
                        sboDataHija.SetProperty("U_BXP_INM_DIRE", sDirectorioXML)
                        sboDataHija.SetProperty("U_BXP_INM_NOMB", sNombreXML)

                        sboServicioGnrl.Update(sboData)
                    Else
                        Throw New Exception("Ocurrió un error al obtener el registro del CFDI, contacte a desarrollo")
                    End If
                End If

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje("Guardando datos del timbre en UDO CFDI... Error" + ex.Message, Variables.Globales.FormasMensajes.BarraEstado)
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                Return False
            Finally
                xmlCFDI = Nothing
                Funciones.Genericas.LiberaObjeto(sboDataArchivos)
                Funciones.Genericas.LiberaObjeto(sboForma)
                Funciones.Genericas.LiberaObjeto(sboServicioCmpn)
                Funciones.Genericas.LiberaObjeto(sboServicioGnrl)
                Funciones.Genericas.LiberaObjeto(sboData)
                Funciones.Genericas.LiberaObjeto(sboDataHijas)
                Funciones.Genericas.LiberaObjeto(sboDataHija)
                Funciones.Genericas.LiberaObjeto(sboParametrosGnrls)
            End Try
        End Function

        Private Function ActualizarDocumentoOrigen(ByVal bVentanaCargada As Boolean, ByVal sFormaUID As String, ByRef sError As String) As Boolean

            Dim sboDoc As Documents = Nothing
            Dim sboST As StockTransfer = Nothing
            Dim sboPago As Payments = Nothing
            Dim sboForma As Form = Nothing

            Try

                Funciones.Genericas.MostrarMensaje("ActualizarDocumentoOrigen", Variables.Globales.FormasMensajes.BarraEstado)

                If bVentanaCargada Then
                    'Recuperamos el form del CFDI
                    sboForma = Variables.Globales.UI_API.Forms.Item(sFormaUID)

                    Funciones.Genericas.MostrarMensaje("ActualizarDocumentoOrigen - etTipOrig " + CType(sboForma.Items.Item("etTipOrig").Specific, EditText).Value.Trim, Variables.Globales.FormasMensajes.BarraEstado)

                    'Inicializamos el documento según su tipo
                    Select Case CType(sboForma.Items.Item("etTipOrig").Specific, EditText).Value.Trim
                        Case "FD"
                            sboDoc = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.oInvoices)
                        Case "NC"
                            sboDoc = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.oCreditNotes)
                        Case "PG"
                            sboPago = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.oIncomingPayments)
                        Case "CP"
                            sboDoc = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.oDeliveryNotes)
                        Case "TS"
                            sboDoc = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.oStockTransfer)
                        Case "SA"
                            sboDoc = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.oInventoryGenExit)
                        Case Else
                            sError = "Documento origen no soportado, contacte a desarrollo"

                            Variables.Globales.DI_API.EndTransaction(BoWfTransOpt.wf_RollBack)

                            Return False
                    End Select

                    'Lo cargamos con el DocEntry
                    If CType(sboForma.Items.Item("etTipOrig").Specific, EditText).Value.Trim = "PG" Then
                        If Not sboPago.GetByKey(CInt(CType(sboForma.Items.Item("etDcEntOrg").Specific, EditText).Value.Trim)) Then
                            Throw New Exception("Error al recuperar el documento origen para sincronizar registros, contacte a desarrollo")
                        End If

                        sboPago.UserFields.Fields.Item("U_BXP_INM_VERS").Value = Variables.Globales.VersionCFDI

                        Select Case Variables.Globales.Sistema_Origen
                            Case Variables.Globales.Origenes.AddOn
                                sboPago.UserFields.Fields.Item("U_BXP_INM_TPTM").Value = "AddOn"
                            Case Variables.Globales.Origenes.Servicio
                                sboPago.UserFields.Fields.Item("U_BXP_INM_TPTM").Value = "Servicio"
                            Case Variables.Globales.Origenes.MonitorDocumentos
                                sboPago.UserFields.Fields.Item("U_BXP_INM_TPTM").Value = "Monitor"
                        End Select

                        sboPago.UserFields.Fields.Item("U_BXP_INM_ESTM").Value = "T"

                        If sboPago.Update <> 0 Then
                            Throw New Exception(String.Format("Error al actualizar el documento: {0} - {1}", Variables.Globales.DI_API.GetLastErrorCode, Variables.Globales.DI_API.GetLastErrorDescription))
                        End If
                    Else
                        If Not sboDoc.GetByKey(CInt(CType(sboForma.Items.Item("etDcEntOrg").Specific, EditText).Value.Trim)) Then
                            Throw New Exception("Error al recuperar el documento origen para sincronizar registros, contacte a desarrollo")
                        End If

                        sboDoc.UserFields.Fields.Item("U_BXP_INM_VERS").Value = Variables.Globales.VersionCFDI

                        Select Case Variables.Globales.Sistema_Origen
                            Case Variables.Globales.Origenes.AddOn
                                sboDoc.UserFields.Fields.Item("U_BXP_INM_TPTM").Value = "AddOn"
                            Case Variables.Globales.Origenes.Servicio
                                sboDoc.UserFields.Fields.Item("U_BXP_INM_TPTM").Value = "Servicio"
                            Case Variables.Globales.Origenes.MonitorDocumentos
                                sboDoc.UserFields.Fields.Item("U_BXP_INM_TPTM").Value = "Monitor"
                        End Select

                        sboDoc.UserFields.Fields.Item("U_BXP_INM_ESTM").Value = "T"

                        If sboDoc.Update <> 0 Then
                            Throw New Exception(String.Format("Error al actualizar el documento: {0} - {1}", Variables.Globales.DI_API.GetLastErrorCode, Variables.Globales.DI_API.GetLastErrorDescription))
                        End If
                    End If
                Else
                    'Inicializamos el documento según su tipo

                    Funciones.Genericas.MostrarMensaje("ActualizarDocumentoOrigen - eTipoDoc " + eTipoDoc.ToString, Variables.Globales.FormasMensajes.BarraEstado)

                    Select Case eTipoDoc
                        Case TiposDoc.FD
                            sboDoc = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.oInvoices)
                        Case TiposDoc.FA
                            sboDoc = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.oDownPayments)
                        Case TiposDoc.NC
                            sboDoc = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.oCreditNotes)
                        Case TiposDoc.CP
                            sboDoc = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.oDeliveryNotes)
                        Case TiposDoc.PG
                            sboPago = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.oIncomingPayments)
                        Case TiposDoc.TS
                            sboST = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.oStockTransfer)
                        Case TiposDoc.SA
                            sboDoc = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.oInventoryGenExit)
                        Case Else
                            sError = "Documento origen no soportado, contacte a desarrollo"

                            Variables.Globales.DI_API.EndTransaction(BoWfTransOpt.wf_RollBack)

                            Return False
                    End Select

                    'Lo cargamos con el DocEntry
                    If eTipoDoc = TiposDoc.PG Then
                        If Not sboPago.GetByKey(iDocEntryDocumento) Then
                            Throw New Exception("Error al recuperar el documento origen para sincronizar registros, contacte a desarrollo")
                        End If

                        sboPago.UserFields.Fields.Item("U_BXP_INM_VERS").Value = Variables.Globales.VersionCFDI

                        Select Case Variables.Globales.Sistema_Origen
                            Case Variables.Globales.Origenes.AddOn
                                sboPago.UserFields.Fields.Item("U_BXP_INM_TPTM").Value = "AddOn"
                            Case Variables.Globales.Origenes.Servicio
                                sboPago.UserFields.Fields.Item("U_BXP_INM_TPTM").Value = "Servicio"
                            Case Variables.Globales.Origenes.MonitorDocumentos
                                sboPago.UserFields.Fields.Item("U_BXP_INM_TPTM").Value = "Monitor"
                        End Select

                        sboPago.UserFields.Fields.Item("U_BXP_INM_ESTM").Value = "T"

                        If sboPago.Update <> 0 Then
                            Throw New Exception(String.Format("Error al actualizar el documento: {0} - {1}", Variables.Globales.DI_API.GetLastErrorCode, Variables.Globales.DI_API.GetLastErrorDescription))
                        End If
                    ElseIf eTipoDoc = TiposDoc.TS Then

                        If Not sboST.GetByKey(iDocEntryDocumento) Then
                            Throw New Exception("Error al recuperar el documento origen para sincronizar registros, contacte a desarrollo")
                        End If

                        sboST.UserFields.Fields.Item("U_BXP_INM_VERS").Value = Variables.Globales.VersionCFDI

                        Select Case Variables.Globales.Sistema_Origen
                            Case Variables.Globales.Origenes.AddOn
                                sboST.UserFields.Fields.Item("U_BXP_INM_TPTM").Value = "AddOn"
                            Case Variables.Globales.Origenes.Servicio
                                sboST.UserFields.Fields.Item("U_BXP_INM_TPTM").Value = "Servicio"
                            Case Variables.Globales.Origenes.MonitorDocumentos
                                sboST.UserFields.Fields.Item("U_BXP_INM_TPTM").Value = "Monitor"
                        End Select

                        sboST.UserFields.Fields.Item("U_BXP_INM_ESTM").Value = "T"

                        If sboST.Update <> 0 Then
                            Throw New Exception(String.Format("Error al actualizar el documento: {0} - {1}", Variables.Globales.DI_API.GetLastErrorCode, Variables.Globales.DI_API.GetLastErrorDescription))
                        End If
                    Else
                        If Not sboDoc.GetByKey(iDocEntryDocumento) Then
                            Throw New Exception("Error al recuperar el documento origen para sincronizar registros, contacte a desarrollo")
                        End If

                        sboDoc.UserFields.Fields.Item("U_BXP_INM_VERS").Value = Variables.Globales.VersionCFDI

                        Select Case Variables.Globales.Sistema_Origen
                            Case Variables.Globales.Origenes.AddOn
                                sboDoc.UserFields.Fields.Item("U_BXP_INM_TPTM").Value = "AddOn"
                            Case Variables.Globales.Origenes.Servicio
                                sboDoc.UserFields.Fields.Item("U_BXP_INM_TPTM").Value = "Servicio"
                            Case Variables.Globales.Origenes.MonitorDocumentos
                                sboDoc.UserFields.Fields.Item("U_BXP_INM_TPTM").Value = "Monitor"
                        End Select

                        sboDoc.UserFields.Fields.Item("U_BXP_INM_ESTM").Value = "T"

                        If sboDoc.Update <> 0 Then
                            Throw New Exception(String.Format("Error al actualizar el documento: {0} - {1}", Variables.Globales.DI_API.GetLastErrorCode, Variables.Globales.DI_API.GetLastErrorDescription))
                        End If
                    End If
                End If

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje("ActualizarDocumentoOrigen Error " + ex.Message, Variables.Globales.FormasMensajes.BarraEstado)
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                Return False
            Finally
                Funciones.Genericas.LiberaObjeto(sboDoc)
                Funciones.Genericas.LiberaObjeto(sboForma)
            End Try
        End Function

        Public Function GeneraPDF(ByVal RutaRPT As String, ByVal sRutaArchivo As String, ByVal sNombreArchivo As String, ByVal bVentanaCargada As Boolean, ByVal sFormaUid As String, ByRef sError As String) As Boolean

            Dim sQuery As SupportLayer.ST.ConsultaSQL
            Dim sNombreParametro As String()
            Dim sValorParametro As String()
            Dim sDirectorioResultado As String
            Dim sboConsulta As Recordset = Nothing
            Dim sboForma As Form = Nothing

            Try
                Funciones.Genericas.MostrarMensaje("Generando PDF...", Variables.Globales.FormasMensajes.BarraEstado)

                'Recuperamos el código del reporte
                sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerReporteIngresosEgresos.sql")

                If bVentanaCargada Then
                    'Recuperamos la forma
                    sboForma = Variables.Globales.UI_API.Forms.Item(sFormaUid)

                    Select Case CType(sboForma.Items.Item("etTipOrig").Specific, EditText).Value.Trim
                        Case "FD"
                            sQuery.Value = sQuery.Value.Replace("@1", "IN('INV1','INV2','INV3')")
                        Case "FA"
                            sQuery.Value = sQuery.Value.Replace("@1", "IN('DPI1','DPI2','DPI3')")
                        Case "CP"
                            sQuery.Value = sQuery.Value.Replace("@1", "IN('DLN1','DLN2','DLN3')")
                        Case "TS"
                            sQuery.Value = sQuery.Value.Replace("@1", "IN('WTR1','WTR2','WTR3')")
                        Case "SA"
                            sQuery.Value = sQuery.Value.Replace("@1", "IN('IGE1','IGE2','IGE3')")
                        Case "NC"
                            sQuery.Value = sQuery.Value.Replace("@1", "IN('RIN1','RIN2')")
                        Case "PG"
                            sQuery.Value = sQuery.Value.Replace("@1", "IN('INV1')")
                        Case Else
                            sError = "Error al obtener el tipo de documento origen para obtener el rpt, contacte a desarrollo"

                            Return False
                    End Select
                Else
                    Select Case eTipoDoc
                        Case TiposDoc.FD
                            sQuery.Value = sQuery.Value.Replace("@1", "IN('INV1','INV2','INV3')")
                        Case TiposDoc.FA
                            sQuery.Value = sQuery.Value.Replace("@1", "IN('DPI1','DPI2','DPI3')")
                        Case TiposDoc.CP
                            sQuery.Value = sQuery.Value.Replace("@1", "IN('DLN1','DLN2','DLN3')")
                        Case TiposDoc.NC
                            sQuery.Value = sQuery.Value.Replace("@1", "IN('RIN1','RIN2')")
                        Case TiposDoc.PG
                            sQuery.Value = sQuery.Value.Replace("@1", "IN('INV1')")
                        Case Else
                            sError = "Error al obtener el tipo de documento origen para obtener el rpt, contacte a desarrollo"

                            Return False
                    End Select
                End If

                sboConsulta = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                sboConsulta.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                If sboConsulta.RecordCount = 0 Then
                    sError = "No se pudo recuperar el reporte para CFDI de ingresos/egresos"

                    Return False
                End If

                'Generamos el PDF
                ReDim sNombreParametro(0)
                ReDim sValorParametro(0)

                sNombreParametro(0) = "DocKey@"

                If bVentanaCargada Then
                    sValorParametro(0) = CType(sboForma.Items.Item("etDcEntOrg").Specific, EditText).Value.Trim
                Else
                    'sValorParametro(0) = DocEntryCFDI.ToString
                    sValorParametro(0) = DocEntryDoc.ToString
                End If

                sDirectorioResultado = Funciones.Genericas.GenerarReporte(RutaRPT, sNombreParametro, sValorParametro, sNombreArchivo, sError, sRutaArchivo)

                Funciones.Genericas.MostrarMensaje("Generando PATH ..." + sDirectorioResultado, Variables.Globales.FormasMensajes.BarraEstado)

                If sError <> String.Empty Then
                    Return False
                End If

                If sDirectorioResultado <> String.Empty Then
                    'Copiarlo a donde sea
                    IO.File.Copy(sDirectorioResultado, String.Format("{0}\{1}", sRutaArchivo, sNombreArchivo), True)
                    IO.File.Delete(sDirectorioResultado)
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
                Funciones.Genericas.LiberaObjeto(sboConsulta)
                Funciones.Genericas.LiberaObjeto(sboForma)
            End Try
        End Function

        Public Function AgregaRegistroPDF(ByVal sDirectorioPDF As String, ByVal sNombrePDF As String, ByVal bVentanaCargada As Boolean, ByVal sFormaUID As String, ByRef sError As String) As Boolean

            Dim iIndice As Integer
            Dim sboDataArchivos As DBDataSource = Nothing
            Dim sboForma As Form = Nothing
            Dim sboServicioCmpn As CompanyService = Nothing
            Dim sboServicioGnrl As GeneralService = Nothing
            Dim sboData As GeneralData = Nothing
            Dim sboDataHijas As GeneralDataCollection = Nothing
            Dim sboDataHija As GeneralData = Nothing
            Dim sboParametrosGnrls As GeneralDataParams = Nothing

            Try
                'Funciones.Genericas.MostrarMensaje("Guardando registro del PDF generado en UDO CFDI...", Variables.Globales.FormasMensajes.BarraEstado)

                If bVentanaCargada Then
                    'Recuperamos la forma
                    sboForma = Variables.Globales.UI_API.Forms.Item(sFormaUID)

                    'Actualizamos la tabla de archivos con el PDF
                    sboDataArchivos = sboForma.DataSources.DBDataSources.Item("@BXP_INM_CFDI_ARCHVS")

                    For iIndice = 0 To sboDataArchivos.Size - 1
                        If sboDataArchivos.GetValue("U_BXP_INM_TIPO", iIndice) = "PDF" Then
                            Return True
                        End If
                    Next

                    iIndice = sboDataArchivos.Size

                    sboDataArchivos.InsertRecord(iIndice)

                    sboDataArchivos.SetValue("U_BXP_INM_TIPO", iIndice, "PDF")
                    sboDataArchivos.SetValue("U_BXP_INM_DIRE", iIndice, sDirectorioPDF)
                    sboDataArchivos.SetValue("U_BXP_INM_NOMB", iIndice, sNombrePDF)

                    CType(sboForma.Items.Item("mtArchiv").Specific, Matrix).LoadFromDataSource()

                    'En teoría el form en automático se ponga en modo update, si no lo esta lo mandamos
                    If sboForma.Mode <> BoFormMode.fm_UPDATE_MODE Then
                        sboForma.Mode = BoFormMode.fm_UPDATE_MODE
                    End If

                    'Mandamos actualizar
                    sboForma.Items.Item("1").Click(BoCellClickType.ct_Regular)
                Else
                    'Obtenemos el company service
                    sboServicioCmpn = Variables.Globales.DI_API.GetCompanyService()

                    'Obtenemos el UDO mediante el Code
                    sboServicioGnrl = sboServicioCmpn.GetGeneralService("BXP_INM_CFDI_HEADER")

                    'Inicializamos parametros para buscar el registro
                    sboParametrosGnrls = sboServicioGnrl.GetDataInterface(GeneralServiceDataInterfaces.gsGeneralDataParams)
                    sboParametrosGnrls.SetProperty("DocEntry", iDocEntryCFDI)

                    'Obtenemos el registro
                    sboData = sboServicioGnrl.GetByParams(sboParametrosGnrls)

                    If Not IsNothing(sboData) Then
                        'Actualizamos la tabla de archivos con el PDF
                        sboDataHijas = sboData.Child("BXP_INM_CFDI_ARCHVS")

                        sboDataHija = sboDataHijas.Add()

                        sboDataHija.SetProperty("U_BXP_INM_TIPO", "PDF")
                        sboDataHija.SetProperty("U_BXP_INM_DIRE", sDirectorioPDF)
                        sboDataHija.SetProperty("U_BXP_INM_NOMB", sNombrePDF)

                        sboServicioGnrl.Update(sboData)
                    Else
                        Throw New Exception("Ocurrió un error al obtener el registro del CFDI, contacte a desarrollo")
                    End If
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
                Funciones.Genericas.LiberaObjeto(sboDataArchivos)
                Funciones.Genericas.LiberaObjeto(sboForma)
                Funciones.Genericas.LiberaObjeto(sboServicioCmpn)
                Funciones.Genericas.LiberaObjeto(sboServicioGnrl)
                Funciones.Genericas.LiberaObjeto(sboData)
                Funciones.Genericas.LiberaObjeto(sboDataHijas)
                Funciones.Genericas.LiberaObjeto(sboDataHija)
                Funciones.Genericas.LiberaObjeto(sboParametrosGnrls)
            End Try
        End Function

        Private Function RecuperarPDF(ByVal sFormaUID As String, ByRef sError As String) As Boolean

            Dim sRutaTimbrado As String
            Dim sNombrePDF As String
            Dim sboForma As Form = Nothing
            Dim sboDataArchivos As DBDataSource = Nothing

            Try
                'Recuperamos el form
                sboForma = Variables.Globales.UI_API.Forms.Item(sFormaUID)

                'Recuperamos de la tabla de archivos la ruta y nombre
                sboDataArchivos = sboForma.DataSources.DBDataSources.Item("@BXP_INM_CFDI_ARCHVS")

                sNombrePDF = sboDataArchivos.GetValue("U_BXP_INM_NOMB", 0).Replace(".xml", ".pdf").Trim

                sRutaTimbrado = sboDataArchivos.GetValue("U_BXP_INM_DIRE", 0).Replace(String.Format("\{0}", sboDataArchivos.GetValue("U_BXP_INM_NOMB", 0)), String.Empty)

                Dim RutaRPT As String


                RutaRPT = Funciones.Genericas.ObtenerDirectorioAccesoSAP(Variables.Globales.ViasAcceso.Anexos, sError)

                If CType(sboForma.Items.Item("etTipOrig").Specific, EditText).Value.Trim() = "FD" Then
                    RutaRPT = RutaRPT + "RPT\" + "CFDI40_INV.RPT"
                ElseIf CType(sboForma.Items.Item("etTipOrig").Specific, EditText).Value.Trim() = "FA" Then
                    RutaRPT = RutaRPT + "RPT\" + "CFDI40_DPI.RPT"
                ElseIf CType(sboForma.Items.Item("etTipOrig").Specific, EditText).Value.Trim() = "CP" Then
                    RutaRPT = RutaRPT + "RPT\" + "CFDI40_CP.RPT"
                ElseIf CType(sboForma.Items.Item("etTipOrig").Specific, EditText).Value.Trim() = "TS" Then
                    RutaRPT = RutaRPT + "RPT\" + "CFDI40_TS.RPT"
                ElseIf CType(sboForma.Items.Item("etTipOrig").Specific, EditText).Value.Trim() = "NC" Then
                    RutaRPT = RutaRPT + "RPT\" + "CFDI40_NC.RPT"
                ElseIf CType(sboForma.Items.Item("etTipOrig").Specific, EditText).Value.Trim() = "PG" Then
                    RutaRPT = RutaRPT + "RPT\" + "CFDI40_PAG.RPT"
                End If

                Funciones.Genericas.MostrarMensaje("Generando 3 RutaRPT 2 " + RutaRPT, Variables.Globales.FormasMensajes.BarraEstado)
                Funciones.Genericas.MostrarMensaje("Generando 3 sNombreArchivo 2 " + sRutaTimbrado, Variables.Globales.FormasMensajes.BarraEstado)
                Funciones.Genericas.MostrarMensaje("Generando 3 sRutaArchivo 2 " + sNombrePDF, Variables.Globales.FormasMensajes.BarraEstado)

                'Generamos el PDF
                If GeneraPDF(RutaRPT, sRutaTimbrado, sNombrePDF, True, sFormaUID, sError) Then
                    'Actualizamos Registro de PDF en UDO de CFDI
                    If Not AgregaRegistroPDF(String.Format("{0}\{1}", sRutaTimbrado, sNombrePDF), sNombrePDF, True, sFormaUID, sError) Then
                        Return False
                    End If
                Else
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
                Funciones.Genericas.LiberaObjeto(sboForma)
                Funciones.Genericas.LiberaObjeto(sboDataArchivos)
            End Try
        End Function

        Public Function ProcesarXML(ByVal bVentanaCargada As Boolean, ByVal sFormaUID As String, ByRef sError As String) As Boolean

            Dim sNombreXMLTemp As String
            Dim sNombreXMLTimbrado As String
            Dim sRutaSAP As String
            Dim sRutaTemp As String
            Dim sRutaTimbrado As String
            Dim sDirectorioTemp As String
            Dim sDirectorioTimbrado As String
            Dim sPAC As String
            Dim sModo As String
            Dim xmlDocumento As XmlDocument = Nothing
            Dim sboForma As Form = Nothing

            Dim sTipoDoc As String = ""
            Dim Tipo As String = ""

            Try
                'Comprobación y creación de carpetas
                sRutaSAP = Funciones.Genericas.ObtenerDirectorioAccesoSAP(Variables.Globales.ViasAcceso.XML, sError)



                If sRutaSAP = "E" Then
                    Return False
                End If

                If sRutaSAP = String.Empty Then
                    sError = "La vía de acceso a XMLs no esta configurada, configurela en el menú de parametrizaciones generales"

                    Return False
                End If

                If sRutaSAP.EndsWith("\") Then
                    sRutaSAP = sRutaSAP.Substring(0, sRutaSAP.Length - 1)
                End If

                Dim sboConsultaTaxIdNum As Recordset = Nothing

                Dim sQuery As SupportLayer.ST.ConsultaSQL

                sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerTaxIdNum.sql")

                sboConsultaTaxIdNum = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                sboConsultaTaxIdNum.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                sboConsultaTaxIdNum.MoveFirst()

                Dim TaxIdNum As String = sboConsultaTaxIdNum.Fields.Item("TaxIdNum").Value.ToString.Trim

                If bVentanaCargada Then
                    'Recuperamos el form
                    sboForma = Variables.Globales.UI_API.Forms.Item(sFormaUID)

                    sRutaTemp = String.Format("{0}\Temp_{1}{2}", sRutaSAP, CType(sboForma.Items.Item("etTipOrig").Specific, EditText).Value.Trim, CType(sboForma.Items.Item("etDcEntOrg").Specific, EditText).Value.Trim)

                    sNombreXMLTemp = String.Format("{0}-{1}-{2}.xml", TaxIdNum, CType(sboForma.Items.Item("etSerieDoc").Specific, EditText).Value.Trim, CType(sboForma.Items.Item("etFolioDoc").Specific, EditText).Value.Trim)

                    sNombreXMLTimbrado = String.Format("{0}-{1}-{2}.xml", TaxIdNum, CType(sboForma.Items.Item("etSerieDoc").Specific, EditText).Value.Trim, CType(sboForma.Items.Item("etFolioDoc").Specific, EditText).Value.Trim)

                    'sNombreXMLTemp = String.Format("{0}_E{1}_N{2}.xml", CType(sboForma.Items.Item("etTipOrig").Specific, EditText).Value.Trim, CType(sboForma.Items.Item("etDcEntOrg").Specific, EditText).Value.Trim, CType(sboForma.Items.Item("etFolioDoc").Specific, EditText).Value.Trim)

                    'sNombreXMLTimbrado = String.Format("{0}_E{1}_N{2}_T.xml", CType(sboForma.Items.Item("etTipOrig").Specific, EditText).Value.Trim, CType(sboForma.Items.Item("etDcEntOrg").Specific, EditText).Value.Trim, CType(sboForma.Items.Item("etFolioDoc").Specific, EditText).Value.Trim)

                    sPAC = CType(sboForma.Items.Item("etPACTimb").Specific, EditText).Value.Trim

                    sModo = CType(sboForma.Items.Item("cbModo").Specific, ComboBox).Selected.Value.Trim

                    Tipo = CType(sboForma.Items.Item("etTipOrig").Specific, EditText).Value.Trim

                    If Tipo = "FD" Then
                        sTipoDoc = "INV"
                    ElseIf Tipo = "NC" Then
                        sTipoDoc = "RIN"
                    ElseIf Tipo = "CP" Then
                        sTipoDoc = "DLN"
                    ElseIf Tipo = "TS" Then
                        sTipoDoc = "WTR"
                    ElseIf Tipo = "SA" Then
                        sTipoDoc = "IGE"
                    ElseIf Tipo = "PG" Then
                        sTipoDoc = "RCT"
                    End If

                    Funciones.Genericas.LiberaObjeto(sboForma)
                Else
                    sRutaTemp = String.Format("{0}\Temp_{1}{2}", sRutaSAP, [Enum].GetName(GetType(TiposDoc), eTipoDoc), CStr(iDocEntryDocumento))

                    sNombreXMLTemp = String.Format("{0}-{1}-{2}.xml", TaxIdNum, sSerie, CStr(iDocNumDocumento))

                    sNombreXMLTimbrado = String.Format("{0}-{1}-{2}.xml", TaxIdNum, sSerie, CStr(iDocNumDocumento))

                    'sNombreXMLTemp = String.Format("{0}_E{1}_N{2}.xml", [Enum].GetName(GetType(TiposDoc), eTipoDoc), CStr(iDocEntryDocumento), CStr(iDocNumDocumento))

                    'sNombreXMLTimbrado = String.Format("{0}_E{1}_N{2}_T.xml", [Enum].GetName(GetType(TiposDoc), eTipoDoc), CStr(iDocEntryDocumento), CStr(iDocNumDocumento))

                    sPAC = sPACTimbrado

                    sModo = sModoTimbrado

                    If [Enum].GetName(GetType(TiposDoc), eTipoDoc).ToString = "FD" Then
                        sTipoDoc = "INV"
                    ElseIf [Enum].GetName(GetType(TiposDoc), eTipoDoc).ToString = "FA" Then
                        sTipoDoc = "DPI"
                    ElseIf [Enum].GetName(GetType(TiposDoc), eTipoDoc).ToString = "CP" Then
                        sTipoDoc = "DLN"
                    ElseIf [Enum].GetName(GetType(TiposDoc), eTipoDoc).ToString = "TS" Then
                        sTipoDoc = "WTR"
                    ElseIf [Enum].GetName(GetType(TiposDoc), eTipoDoc).ToString = "SA" Then
                        sTipoDoc = "IGE"
                    ElseIf [Enum].GetName(GetType(TiposDoc), eTipoDoc).ToString = "NC" Then
                        sTipoDoc = "RIN"
                    ElseIf [Enum].GetName(GetType(TiposDoc), eTipoDoc).ToString = "PG" Then
                        sTipoDoc = "RCT"
                    End If

                End If

                If Not Directory.Exists(sRutaTemp) Then
                    Directory.CreateDirectory(sRutaTemp)
                End If

                sDirectorioTemp = String.Format("{0}\{1}", sRutaTemp, sNombreXMLTemp)

                sRutaTimbrado = String.Format("{0}\SAT\{1}\{2}\{3}", sRutaSAP, Date.Now.Year.ToString, Date.Now.Month.ToString, Date.Now.Day.ToString)

                sDirectorioTimbrado = String.Format("{0}\{1}", sRutaTimbrado, sNombreXMLTimbrado)

                Funciones.Genericas.MostrarMensaje("Generando sDirectorioTemp - " + sDirectorioTemp, Variables.Globales.FormasMensajes.BarraEstado)
                Funciones.Genericas.MostrarMensaje("Generando sRutaTimbrado - " + sRutaTimbrado, Variables.Globales.FormasMensajes.BarraEstado)
                Funciones.Genericas.MostrarMensaje("Generando sDirectorioTimbrado - " + sDirectorioTimbrado, Variables.Globales.FormasMensajes.BarraEstado)

                If Not Directory.Exists(sRutaTimbrado) Then
                    Directory.CreateDirectory(sRutaTimbrado)
                End If

                'Generamos XML
                If Not GenerarXML(sDirectorioTemp, bVentanaCargada, sFormaUID, sTipoDoc, xmlDocumento, sError) Then
                    Return False
                End If

                'Generamos cadena original
                If Not GenerarCadenaOriginal(xmlDocumento, sRutaTemp, sDirectorioTemp, sError) Then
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
                Funciones.Genericas.LiberaObjeto(sboForma)
            End Try
        End Function


        Private Function GenerarAddenda(ByVal sDirectorioXMLTemp As String,
                                        ByVal sDirectorioXML As String,
                                        ByRef sError As String,
                                        ByVal bVentanaCargada As Boolean,
                                        ByVal sFormaUID As String,
                                        ByVal sRuta As String,
                                        ByVal sTipo As String) As Boolean

            Dim sboForma As Form = Nothing
            Dim iDocEntry As Integer
            Dim Addenda As String = ""

            Try

                If bVentanaCargada Then
                    sboForma = Variables.Globales.UI_API.Forms.Item(sFormaUID)
                    iDocEntry = CType(sboForma.Items.Item("etIdTimb").Specific, EditText).Value.Trim
                Else
                    iDocEntry = iDocEntryCFDI
                End If

                Dim sboConsultaAddenda As Recordset = Nothing
                Dim sboConsultaAddenda_01 As Recordset = Nothing
                Dim sboConsultaAddenda_02 As Recordset = Nothing
                Dim sboConsultaAddenda_03 As Recordset = Nothing
                Dim sboConsultaAddenda_04 As Recordset = Nothing
                Dim sboConsultaAddenda_05 As Recordset = Nothing
                Dim sboConsultaAddenda_06 As Recordset = Nothing

                Dim sQuery As SupportLayer.ST.ConsultaSQL

                sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_Addenda.sql")

                sQuery.Value = sQuery.Value.Replace("@1", iDocEntry.ToString)

                sboConsultaAddenda = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                sboConsultaAddenda.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                sboConsultaAddenda.MoveFirst()

                Dim DocEntryDocAct As String = sboConsultaAddenda.Fields.Item("DocEntry").Value.ToString.Trim

                Addenda = sboConsultaAddenda.Fields.Item("U_BXP_Addenda").Value.ToString.Trim

                If Addenda = "W" Then

                    sDirectorioXML = sDirectorioXML.Replace("SAT", "EDI-WALMART")
                    sRuta = sRuta.Replace("SAT", "EDI-WALMART")

                    If Not Directory.Exists(sRuta) Then
                        Directory.CreateDirectory(sRuta)
                    End If

                    Dim sAddenda As New Text.StringBuilder()

                    Dim XmlDoc As XmlDocument = New XmlDocument
                    Dim Level0 As XmlElement = Nothing
                    Dim Level1 As XmlElement = Nothing
                    Dim Level2 As XmlElement = Nothing
                    Dim Level3 As XmlElement = Nothing
                    Dim Level4 As XmlElement = Nothing
                    Dim Level5 As XmlElement = Nothing
                    Dim Level6 As XmlElement = Nothing

                    Dim attr As XmlAttribute = Nothing

                    If File.Exists(sDirectorioXML) Then
                        File.Delete(sDirectorioXML)
                    End If

                    Funciones.Genericas.MostrarMensaje("Generar Ruta Timbrado - " + sDirectorioXMLTemp, Variables.Globales.FormasMensajes.BarraEstado)
                    Funciones.Genericas.MostrarMensaje("Generar Ruta Addenda - " + sDirectorioXML, Variables.Globales.FormasMensajes.BarraEstado)

                    XmlDoc.Load(sDirectorioXMLTemp)


                    Select Case Variables.Globales.DI_API.DbServerType
                        Case BoDataServerTypes.dst_HANADB
                            sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_W_01.sql")
                        Case Else
                            sQuery.Value = ""   'Agregar consulta SQL
                    End Select

                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                    sboConsultaAddenda_01 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_01.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    sboConsultaAddenda_01.MoveFirst()

                    Select Case Variables.Globales.DI_API.DbServerType
                        Case BoDataServerTypes.dst_HANADB
                            sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_W_02.sql")
                        Case Else
                            sQuery.Value = ""   'Agregar consulta SQL
                    End Select


                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                    sboConsultaAddenda_02 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_02.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)
                    sboConsultaAddenda_02.MoveFirst()


                    Select Case Variables.Globales.DI_API.DbServerType
                        Case BoDataServerTypes.dst_HANADB
                            sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_W_03.sql")
                        Case Else
                            sQuery.Value = String.Empty   'Agregar consulta SQL
                    End Select


                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)


                    sboConsultaAddenda_03 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_03.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)
                    sboConsultaAddenda_03.MoveFirst()

                    'sboConsultaAddenda_03 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    'sboConsultaAddenda_03.DoQuery(sQuery)

                    'sboConsultaAddenda_03.MoveFirst()

                    Select Case Variables.Globales.DI_API.DbServerType
                        Case BoDataServerTypes.dst_HANADB
                            sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_W_04.sql")
                        Case Else
                            sQuery.Value = String.Empty   'Agregar consulta SQL
                    End Select


                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                    sboConsultaAddenda_04 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_04.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)
                    sboConsultaAddenda_04.MoveFirst()

                    'sboConsultaAddenda_04 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    'sboConsultaAddenda_04.DoQuery(sQuery)

                    'sboConsultaAddenda_04.MoveFirst()

                    Select Case Variables.Globales.DI_API.DbServerType
                        Case BoDataServerTypes.dst_HANADB
                            sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_W_05.sql")
                        Case Else
                            sQuery.Value = String.Empty   'Agregar consulta SQL
                    End Select


                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                    sboConsultaAddenda_05 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_05.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)
                    sboConsultaAddenda_05.MoveFirst()

                    'sboConsultaAddenda_05 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    'sboConsultaAddenda_05.DoQuery(sQuery)

                    'sboConsultaAddenda_05.MoveFirst()

                    Select Case Variables.Globales.DI_API.DbServerType
                        Case BoDataServerTypes.dst_HANADB
                            sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_W_06.sql")
                        Case Else
                            sQuery.Value = String.Empty   'Agregar consulta SQL
                    End Select


                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                    sboConsultaAddenda_06 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_06.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)
                    sboConsultaAddenda_06.MoveFirst()

                    'sboConsultaAddenda_06 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    'sboConsultaAddenda_06.DoQuery(sQuery)

                    'sboConsultaAddenda_06.MoveFirst()


                    Level0 = XmlDoc.CreateElement("cfdi:Addenda", "http://www.sat.gob.mx/cfd/4")
                    Level0 = XmlDoc.CreateElement("cfdi", "Addenda", "http://www.sat.gob.mx/cfd/4")
                    Level1 = XmlDoc.CreateElement("Documento")

                    Dim sEncabezado As String = buildHeader(sboConsultaAddenda_01, DocEntryDocAct.ToString)
                    Dim sReceptor As String = buildReciever(sboConsultaAddenda_02)
                    Dim sEmisor As String = buildIssuing(sboConsultaAddenda_03)
                    Dim sEntrega As String = buildDelivery(sboConsultaAddenda_04)
                    Dim sDetalle As String = buildDetail(sboConsultaAddenda_05)
                    Dim sResumen As String = buildSummary(sboConsultaAddenda_06)

                    sAddenda.Append(sEncabezado)
                    sAddenda.Append(sReceptor)
                    sAddenda.Append(sEmisor)
                    sAddenda.Append(sEntrega)
                    sAddenda.Append(sDetalle)
                    sAddenda.Append(sResumen)

                    sboConsultaAddenda_01.MoveFirst()

                    Dim array As String() = sAddenda.ToString().Split("'"c)
                    Dim num As Integer = array.Length - 1

                    'Dim sEndSeg As String = EndSegment(sAddenda.ToString.Length, DocEntryDocAct.ToString, sboConsultaAddenda_01.Fields.Item("serie").Value.ToString.Trim, sboConsultaAddenda_01.Fields.Item("ifolio").Value.ToString.Trim)
                    Dim sEndSeg As String = EndSegment(num, DocEntryDocAct.ToString, sboConsultaAddenda_01.Fields.Item("serie").Value.ToString.Trim, sboConsultaAddenda_01.Fields.Item("ifolio").Value.ToString.Trim)
                    sAddenda.Append(sEndSeg)

                    Level1.InnerText = sAddenda.ToString

                    Level0.AppendChild(Level1)

                    XmlDoc.DocumentElement.AppendChild(Level0)

                    XmlDoc.Save(sDirectorioXML)

                End If

                If Addenda = "CMX" Then

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 1 - " + sDirectorioXMLTemp, Variables.Globales.FormasMensajes.BarraEstado)

                    sDirectorioXML = sDirectorioXML.Replace("SAT", "CITY-FRESKO")
                    sRuta = sRuta.Replace("SAT", "CITY-FRESKO")

                    If Not Directory.Exists(sRuta) Then
                        Directory.CreateDirectory(sRuta)
                    End If

                    Dim XmlDoc As XmlDocument = New XmlDocument
                    Dim Level0 As XmlElement = Nothing
                    Dim Level1 As XmlElement = Nothing
                    Dim Level2 As XmlElement = Nothing
                    Dim Level3 As XmlElement = Nothing
                    Dim Level4 As XmlElement = Nothing
                    Dim Level5 As XmlElement = Nothing
                    Dim Level6 As XmlElement = Nothing

                    Dim attr As XmlAttribute = Nothing

                    If File.Exists(sDirectorioXML) Then
                        File.Delete(sDirectorioXML)
                    End If

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 2 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Funciones.Genericas.MostrarMensaje("Generar Ruta Timbrado - " + sDirectorioXMLTemp, Variables.Globales.FormasMensajes.BarraEstado)
                    Funciones.Genericas.MostrarMensaje("Generar Ruta Addenda - " + sDirectorioXML, Variables.Globales.FormasMensajes.BarraEstado)

                    XmlDoc.Load(sDirectorioXMLTemp)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 3 - ", Variables.Globales.FormasMensajes.BarraEstado)


                    Select Case Variables.Globales.DI_API.DbServerType
                        Case BoDataServerTypes.dst_HANADB
                            sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_CMX_01.sql")
                        Case Else
                            sQuery.Value = String.Empty   'Agregar consulta SQL
                    End Select

                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)
                    sQuery.Value = sQuery.Value.Replace("@TO", sTipo)

                    sboConsultaAddenda_01 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_01.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)
                    sboConsultaAddenda_01.MoveFirst()



                    'sboConsultaAddenda_01 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                    'sboConsultaAddenda_01.DoQuery(sQuery)

                    'sboConsultaAddenda_01.MoveFirst()

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 4 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Select Case Variables.Globales.DI_API.DbServerType
                        Case BoDataServerTypes.dst_HANADB
                            sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_CMX_02.sql")
                        Case Else
                            sQuery.Value = String.Empty   'Agregar consulta SQL
                    End Select

                    sQuery.Value = sQuery.Value.Replace("@TO", sTipo)
                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                    sboConsultaAddenda_02 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_02.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)
                    sboConsultaAddenda_02.MoveFirst()

                    'sboConsultaAddenda_02 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    'sboConsultaAddenda_02.DoQuery(sQuery)

                    'sboConsultaAddenda_02.MoveFirst()

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 5 - ", Variables.Globales.FormasMensajes.BarraEstado)


                    Level0 = XmlDoc.CreateElement("cfdi:Addenda", "http://www.sat.gob.mx/cfd/4")
                    Level0 = XmlDoc.CreateElement("cfdi", "Addenda", "http://www.sat.gob.mx/cfd/4")

                    'Level0 = XmlDoc.CreateElement("cfdi: Addenda", "http://www.sat.gob.mx/cfd/4")
                    'Level0 = XmlDoc.CreateElement("cfdi", "Addenda", "http://www.sat.gob.mx/cfd/4")
                    Level1 = XmlDoc.CreateElement("requestForPayment")

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 6 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Dim mes As String = CStr(CDate(sboConsultaAddenda_01.Fields.Item("DocDate").Value.ToString.Trim).Month)
                    Dim dia As String = CStr(CDate(sboConsultaAddenda_01.Fields.Item("DocDate").Value.ToString.Trim).Day)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 7 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    If mes.Length = 1 Then
                        mes = "0" + mes
                    End If

                    If dia.Length = 1 Then
                        dia = "0" + dia
                    End If

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 8 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    attr = XmlDoc.CreateAttribute("DeliveryDate")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, CStr(CDate(sboConsultaAddenda_01.Fields.Item("DocDate").Value.ToString.Trim).Year) + "-" + mes + "-" + dia)

                    attr = XmlDoc.CreateAttribute("documentStatus")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, "ORIGINAL")

                    attr = XmlDoc.CreateAttribute("documentStructureVersion")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, "AMC7.1")

                    attr = XmlDoc.CreateAttribute("contentVersion")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, "1.3.1")

                    attr = XmlDoc.CreateAttribute("type")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, "SimpleInvoiceType")

                    Level2 = XmlDoc.CreateElement("requestForPaymentIdentification")

                    Level3 = XmlDoc.CreateElement("entityType")
                    Level3.InnerText = "INVOICE"
                    Level2.AppendChild(Level3)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 9 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("uniqueCreatorIdentification")
                    Level3.InnerText = CStr(sboConsultaAddenda_01.Fields.Item("SeriesName").Value.ToString.Trim) + CStr(sboConsultaAddenda_01.Fields.Item("DocNum").Value.ToString.Trim)
                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    'Level2 = XmlDoc.CreateElement("specialInstruction")

                    'attr = XmlDoc.CreateAttribute("code")
                    'Level2.Attributes.Append(attr)
                    'Level2.SetAttribute(attr.Name, "AAB")

                    'Level3 = XmlDoc.CreateElement("text")
                    'Level3.InnerText = "30 días"
                    'Level2.AppendChild(Level3)

                    'Level1.AppendChild(Level2)

                    'Level2 = XmlDoc.CreateElement("specialInstruction")

                    'attr = XmlDoc.CreateAttribute("code")
                    'Level2.Attributes.Append(attr)
                    'Level2.SetAttribute(attr.Name, "PUR")

                    'Level3 = XmlDoc.CreateElement("text")
                    'Level3.InnerText = "PRONTO PAGO GENERA DESCUENTO"
                    'Level2.AppendChild(Level3)

                    'Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("specialInstruction")

                    attr = XmlDoc.CreateAttribute("code")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, "ZZZ")

                    Level3 = XmlDoc.CreateElement("text")
                    Dim DocTotalLetra As String = CantidadALetras(CDbl(sboConsultaAddenda_01.Fields.Item("DocTotal").Value.ToString.Trim), "M.N.")
                    Level3.InnerText = DocTotalLetra '"MIL SETECIENTOS SESENTA 88/100 M.N."
                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("orderIdentification")

                    Level3 = XmlDoc.CreateElement("referenceIdentification")

                    attr = XmlDoc.CreateAttribute("type")
                    Level3.Attributes.Append(attr)
                    Level3.SetAttribute(attr.Name, "ON")

                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDPR").Value.ToString.Trim
                    Level2.AppendChild(Level3)



                    Funciones.Genericas.MostrarMensaje("Addenda CMX 10 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("ReferenceDate")
                    Level3.InnerText = CStr(CDate(sboConsultaAddenda_01.Fields.Item("DocDate").Value.ToString.Trim).Year) + "-" + mes + "-" + dia
                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 11 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level2 = XmlDoc.CreateElement("AdditionalInformation")
                    Level3 = XmlDoc.CreateElement("referenceIdentification")
                    Level3.InnerText = "0"

                    attr = XmlDoc.CreateAttribute("type")
                    Level3.Attributes.Append(attr)
                    Level3.SetAttribute(attr.Name, "ATZ")

                    Level2.AppendChild(Level3)
                    Level1.AppendChild(Level2)


                    Level2 = XmlDoc.CreateElement("buyer")

                    Level3 = XmlDoc.CreateElement("gln")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDER").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("contactInformation")
                    Level4 = XmlDoc.CreateElement("personOrDepartmentName")
                    Level5 = XmlDoc.CreateElement("text")
                    Level5.InnerText = sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_PDNA").Value.ToString.Trim
                    Level4.AppendChild(Level5)
                    Level3.AppendChild(Level4)
                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("seller")

                    Level3 = XmlDoc.CreateElement("gln")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDEP").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 12 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("alternatePartyIdentification")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("GlblLocNum").Value.ToString.Trim

                    attr = XmlDoc.CreateAttribute("type")
                    Level3.Attributes.Append(attr)
                    Level3.SetAttribute(attr.Name, "SELLER_ASSIGNED_IDENTIFIER_FOR_A_PARTY")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_SFOE").Value.ToString.Trim

                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("shipTo")
                    Level3 = XmlDoc.CreateElement("gln")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDCR").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    'Level3 = XmlDoc.CreateElement("nameAndAddress")

                    'Level4 = XmlDoc.CreateElement("name")
                    'Level3.AppendChild(Level4)

                    'Level4 = XmlDoc.CreateElement("streetAddressOne")
                    'Level4.InnerText = "CALZADA VALLEJO 980"
                    'Level3.AppendChild(Level4)

                    'Level4 = XmlDoc.CreateElement("city")
                    'Level4.InnerText = "Ciudad de Mexico"
                    'Level3.AppendChild(Level4)

                    'Level4 = XmlDoc.CreateElement("postalCode")
                    'Level3.AppendChild(Level4)

                    'Level2.AppendChild(Level3)
                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("currency")

                    attr = XmlDoc.CreateAttribute("currencyISOCode")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, "MXN")

                    Level3 = XmlDoc.CreateElement("currencyFunction")
                    Level3.InnerText = "BILLING_CURRENCY"
                    Level2.AppendChild(Level3)

                    'Level3 = XmlDoc.CreateElement("rateOfChange")
                    'Level3.InnerText = "1.0000"
                    'Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    'Level2 = XmlDoc.CreateElement("paymentTerms")

                    'attr = XmlDoc.CreateAttribute("PaymentTermsRelationTime")
                    'Level2.Attributes.Append(attr)
                    'Level2.SetAttribute(attr.Name, "REFERENCE_AFTER")

                    'attr = XmlDoc.CreateAttribute("paymentTermsEvent")
                    'Level2.Attributes.Append(attr)
                    'Level2.SetAttribute(attr.Name, "DATE_OF_INVOICE")

                    'Level3 = XmlDoc.CreateElement("netPayment")

                    'attr = XmlDoc.CreateAttribute("netPaymentTermsType")
                    'Level3.Attributes.Append(attr)
                    'Level3.SetAttribute(attr.Name, "BASIC_NET")

                    'Level4 = XmlDoc.CreateElement("paymentTimePeriod")

                    'Level5 = XmlDoc.CreateElement("timePeriodDue")

                    'attr = XmlDoc.CreateAttribute("timePeriod")
                    'Level5.Attributes.Append(attr)
                    'Level5.SetAttribute(attr.Name, "DAYS")

                    'Level6 = XmlDoc.CreateElement("value")
                    'Level6.InnerText = sboConsultaAddenda_01.Fields.Item("ExtraDays").Value.ToString.Trim

                    'Level5.AppendChild(Level6)

                    'Level4.AppendChild(Level5)

                    'Level3.AppendChild(Level4)

                    'Level2.AppendChild(Level3)

                    'Level1.AppendChild(Level2)

                    'Level2 = XmlDoc.CreateElement("shipmentDetail")
                    'Level2.InnerText = "36201"

                    'Level1.AppendChild(Level2)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 13 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    For iIndiceAddenda = 0 To sboConsultaAddenda_02.RecordCount - 1
                        Level2 = XmlDoc.CreateElement("lineItem")
                        Level2.InnerText = ""

                        attr = XmlDoc.CreateAttribute("type")
                        Level2.Attributes.Append(attr)
                        Level2.SetAttribute(attr.Name, "SimpleInvoiceLineItemType")

                        attr = XmlDoc.CreateAttribute("number")
                        Level2.Attributes.Append(attr)
                        Level2.SetAttribute(attr.Name, sboConsultaAddenda_02.Fields.Item("VisOrder").Value.ToString.Trim)

                        Level3 = XmlDoc.CreateElement("tradeItemIdentification")

                        Level4 = XmlDoc.CreateElement("gtin")
                        Level4.InnerText = sboConsultaAddenda_02.Fields.Item("CodeBars").Value.ToString.Trim

                        Level3.AppendChild(Level4)

                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("alternateTradeItemIdentification")
                        Level3.InnerText = sboConsultaAddenda_02.Fields.Item("CodeBars").Value.ToString.Trim

                        attr = XmlDoc.CreateAttribute("type")
                        Level3.Attributes.Append(attr)
                        Level3.SetAttribute(attr.Name, "BUYER_ASSIGNED")

                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("tradeItemDescriptionInformation")

                        attr = XmlDoc.CreateAttribute("language")
                        Level3.Attributes.Append(attr)
                        Level3.SetAttribute(attr.Name, "ES")

                        Level4 = XmlDoc.CreateElement("longText")
                        Level4.InnerText = sboConsultaAddenda_02.Fields.Item("Dscription").Value.ToString.Trim
                        Level3.AppendChild(Level4)

                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("invoicedQuantity")

                        attr = XmlDoc.CreateAttribute("unitOfMeasure")
                        Level3.Attributes.Append(attr)
                        Level3.SetAttribute(attr.Name, "KGS")

                        Level3.InnerText = sboConsultaAddenda_02.Fields.Item("invoicedQuantity").Value.ToString.Trim

                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("grossPrice")

                        Level4 = XmlDoc.CreateElement("Amount")
                        Level4.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_02.Fields.Item("grossPrice").Value.ToString.Trim, sError)
                        'Level4.InnerText = sboConsultaAddenda_02.Fields.Item("grossPrice").Value.ToString.Trim

                        Level3.AppendChild(Level4)

                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("netPrice")

                        Level4 = XmlDoc.CreateElement("Amount")
                        Level4.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_02.Fields.Item("grossPrice").Value.ToString.Trim, sError)
                        'Level4.InnerText = sboConsultaAddenda_02.Fields.Item("grossPrice").Value.ToString.Trim

                        Level3.AppendChild(Level4)

                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("AdditionalInformation")

                        Level4 = XmlDoc.CreateElement("referenceIdentification")

                        Level4.InnerText = sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDPR").Value.ToString.Trim

                        attr = XmlDoc.CreateAttribute("type")
                        Level4.Attributes.Append(attr)
                        Level4.SetAttribute(attr.Name, "ON")

                        Level3.AppendChild(Level4)

                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("totalLineAmount")

                        Level4 = XmlDoc.CreateElement("grossAmount")

                        Level5 = XmlDoc.CreateElement("Amount")
                        Level5.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_02.Fields.Item("LineTotal").Value.ToString.Trim, sError)
                        'Level5.InnerText = sboConsultaAddenda_02.Fields.Item("LineTotal").Value.ToString.Trim

                        Level4.AppendChild(Level5)

                        Level3.AppendChild(Level4)

                        Level4 = XmlDoc.CreateElement("netAmount")

                        Level5 = XmlDoc.CreateElement("Amount")
                        Level5.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_02.Fields.Item("LineTotal").Value.ToString.Trim, sError)
                        'Level5.InnerText = sboConsultaAddenda_02.Fields.Item("LineTotal").Value.ToString.Trim

                        Level4.AppendChild(Level5)

                        Level3.AppendChild(Level4)


                        Level2.AppendChild(Level3)

                        Level1.AppendChild(Level2)

                        sboConsultaAddenda_02.MoveNext()

                    Next

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 14 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level2 = XmlDoc.CreateElement("totalAmount")

                    Level3 = XmlDoc.CreateElement("Amount")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("BaseAmount").Value.ToString.Trim, sError)
                    'Level3.InnerText = sboConsultaAddenda_01.Fields.Item("BaseAmount").Value.ToString.Trim

                    Level2.AppendChild(Level3)
                    Level1.AppendChild(Level2)

                    'Level2 = XmlDoc.CreateElement("TotalAllowanceCharge")

                    'attr = XmlDoc.CreateAttribute("allowanceOrChargeType")
                    'Level2.Attributes.Append(attr)
                    'Level2.SetAttribute(attr.Name, "ALLOWANCE")

                    'Level3 = XmlDoc.CreateElement("Amount")
                    'Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, "0.00", sError)
                    ''Level3.InnerText = sboConsultaAddenda_01.Fields.Item("BaseAmount").Value.ToString.Trim

                    'Level2.AppendChild(Level3)
                    'Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("baseAmount")

                    Level3 = XmlDoc.CreateElement("Amount")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("BaseAmount").Value.ToString.Trim, sError)
                    'Level3.InnerText = sboConsultaAddenda_01.Fields.Item("BaseAmount").Value.ToString.Trim

                    Level2.AppendChild(Level3)
                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("tax")

                    attr = XmlDoc.CreateAttribute("type")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, "VAT")

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 15 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("taxPercentage")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("TaxRate").Value.ToString.Trim, sError)
                    'Level3.InnerText = sboConsultaAddenda_01.Fields.Item("TaxRate").Value.ToString.Trim

                    Level2.AppendChild(Level3)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 16 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("taxAmount")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("taxAmount").Value.ToString.Trim, sError)
                    'Level3.InnerText = sboConsultaAddenda_01.Fields.Item("taxAmount").Value.ToString.Trim

                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("taxCategory")
                    Level3.InnerText = "TRANSFERIDO"

                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("payableAmount")

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 17 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("Amount")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("DocTotal").Value.ToString.Trim, sError)
                    'Level3.InnerText = sboConsultaAddenda_01.Fields.Item("DocTotal").Value.ToString.Trim

                    Level2.AppendChild(Level3)
                    Level1.AppendChild(Level2)

                    Level0.AppendChild(Level1)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 18 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    XmlDoc.DocumentElement.AppendChild(Level0)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 18 - " + sDirectorioXML, Variables.Globales.FormasMensajes.BarraEstado)

                    XmlDoc.Save(sDirectorioXML)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 19 - ", Variables.Globales.FormasMensajes.BarraEstado)

                End If

                If Addenda = "CHE" Then

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 1 - " + sDirectorioXMLTemp, Variables.Globales.FormasMensajes.BarraEstado)

                    sDirectorioXML = sDirectorioXML.Replace("SAT", "CHEDRAUI")
                    sRuta = sRuta.Replace("SAT", "CHEDRAUI")

                    If Not Directory.Exists(sRuta) Then
                        Directory.CreateDirectory(sRuta)
                    End If

                    Dim XmlDoc As XmlDocument = New XmlDocument
                    Dim Level0 As XmlElement = Nothing
                    Dim Level1 As XmlElement = Nothing
                    Dim Level2 As XmlElement = Nothing
                    Dim Level3 As XmlElement = Nothing
                    Dim Level4 As XmlElement = Nothing
                    Dim Level5 As XmlElement = Nothing
                    Dim Level6 As XmlElement = Nothing

                    Dim attr As XmlAttribute = Nothing

                    If File.Exists(sDirectorioXML) Then
                        File.Delete(sDirectorioXML)
                    End If

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 2 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Funciones.Genericas.MostrarMensaje("Generar Ruta Timbrado - " + sDirectorioXMLTemp, Variables.Globales.FormasMensajes.BarraEstado)
                    Funciones.Genericas.MostrarMensaje("Generar Ruta Addenda - " + sDirectorioXML, Variables.Globales.FormasMensajes.BarraEstado)

                    XmlDoc.Load(sDirectorioXMLTemp)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 3 - ", Variables.Globales.FormasMensajes.BarraEstado)


                    Select Case Variables.Globales.DI_API.DbServerType
                        Case BoDataServerTypes.dst_HANADB
                            sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_CMX_01.sql")
                        Case Else
                            sQuery.Value = String.Empty   'Agregar consulta SQL
                    End Select

                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)
                    sQuery.Value = sQuery.Value.Replace("@TO", sTipo)

                    sboConsultaAddenda_01 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_01.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)
                    sboConsultaAddenda_01.MoveFirst()



                    'sboConsultaAddenda_01 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                    'sboConsultaAddenda_01.DoQuery(sQuery)

                    'sboConsultaAddenda_01.MoveFirst()

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 4 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Select Case Variables.Globales.DI_API.DbServerType
                        Case BoDataServerTypes.dst_HANADB
                            sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_CMX_02.sql")
                        Case Else
                            sQuery.Value = String.Empty   'Agregar consulta SQL
                    End Select

                    sQuery.Value = sQuery.Value.Replace("@TO", sTipo)
                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                    sboConsultaAddenda_02 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_02.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)
                    sboConsultaAddenda_02.MoveFirst()

                    sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_Addenda_01.sql")

                    sQuery.Value = sQuery.Value.Replace("@TO", sTipo)
                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                    sboConsultaAddenda_03 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_03.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    sboConsultaAddenda_03.MoveFirst()

                    sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_CMX_03.sql")

                    sQuery.Value = sQuery.Value.Replace("@TO", sTipo)
                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                    sboConsultaAddenda_04 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_04.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    sboConsultaAddenda_04.MoveFirst()

                    'sboConsultaAddenda_02 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    'sboConsultaAddenda_02.DoQuery(sQuery)

                    'sboConsultaAddenda_02.MoveFirst()

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 5 - ", Variables.Globales.FormasMensajes.BarraEstado)


                    Level0 = XmlDoc.CreateElement("cfdi:Addenda", "http://www.sat.gob.mx/cfd/4")
                    Level0 = XmlDoc.CreateElement("cfdi", "Addenda", "http://www.sat.gob.mx/cfd/4")

                    'Level0 = XmlDoc.CreateElement("cfdi: Addenda", "http://www.sat.gob.mx/cfd/4")
                    'Level0 = XmlDoc.CreateElement("cfdi", "Addenda", "http://www.sat.gob.mx/cfd/4")
                    Level1 = XmlDoc.CreateElement("requestForPayment")

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 6 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Dim mes As String = CStr(CDate(sboConsultaAddenda_01.Fields.Item("DocDate").Value.ToString.Trim).Month)
                    Dim dia As String = CStr(CDate(sboConsultaAddenda_01.Fields.Item("DocDate").Value.ToString.Trim).Day)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 7 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    If mes.Length = 1 Then
                        mes = "0" + mes
                    End If

                    If dia.Length = 1 Then
                        dia = "0" + dia
                    End If

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 8 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    attr = XmlDoc.CreateAttribute("DeliveryDate")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, CStr(CDate(sboConsultaAddenda_01.Fields.Item("DocDate").Value.ToString.Trim).Year) + "-" + mes + "-" + dia)

                    attr = XmlDoc.CreateAttribute("documentStatus")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, "ORIGINAL")

                    attr = XmlDoc.CreateAttribute("documentStructureVersion")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, "AMC7.1")

                    attr = XmlDoc.CreateAttribute("contentVersion")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, "1.3.1")

                    attr = XmlDoc.CreateAttribute("type")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, "SimpleInvoiceType")

                    Level2 = XmlDoc.CreateElement("requestForPaymentIdentification")

                    Level3 = XmlDoc.CreateElement("entityType")
                    If sTipo = "INV" Then
                        Level3.InnerText = "INVOICE"
                    ElseIf sTipo = "RIN" Then
                        Level3.InnerText = "CREDIT_NOTE"
                    End If

                    Level2.AppendChild(Level3)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 9 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("uniqueCreatorIdentification")
                    Level3.InnerText = CStr(sboConsultaAddenda_01.Fields.Item("SeriesName").Value.ToString.Trim) + CStr(sboConsultaAddenda_01.Fields.Item("DocNum").Value.ToString.Trim)
                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)


                    Level2 = XmlDoc.CreateElement("specialInstruction")

                    attr = XmlDoc.CreateAttribute("code")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, "ZZZ")

                    Level3 = XmlDoc.CreateElement("text")
                    Dim DocTotalLetra As String = CantidadALetras(CDbl(sboConsultaAddenda_01.Fields.Item("DocTotal").Value.ToString.Trim), "M.N.")
                    Level3.InnerText = DocTotalLetra '"MIL SETECIENTOS SESENTA 88/100 M.N."
                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)



                    Level2 = XmlDoc.CreateElement("orderIdentification")

                    Level3 = XmlDoc.CreateElement("referenceIdentification")

                    attr = XmlDoc.CreateAttribute("type")
                    Level3.Attributes.Append(attr)
                    Level3.SetAttribute(attr.Name, "ON")

                    Level3.InnerText = sboConsultaAddenda_03.Fields.Item("OrdenDeCompra").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 10 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("ReferenceDate")
                    Level3.InnerText = CStr(CDate(sboConsultaAddenda_01.Fields.Item("DocDate").Value.ToString.Trim).Year) + "-" + mes + "-" + dia
                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    'Funciones.Genericas.MostrarMensaje("Addenda CMX 11 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    'Level2 = XmlDoc.CreateElement("AdditionalInformation")
                    'Level3 = XmlDoc.CreateElement("referenceIdentification")
                    'Level3.InnerText = sboConsultaAddenda_03.Fields.Item("NumeroRemision").Value.ToString.Trim

                    'attr = XmlDoc.CreateAttribute("type")
                    'Level3.Attributes.Append(attr)
                    'Level3.SetAttribute(attr.Name, "IV")

                    'Level2.AppendChild(Level3)
                    'Level1.AppendChild(Level2)


                    Level2 = XmlDoc.CreateElement("buyer")

                    Level3 = XmlDoc.CreateElement("gln")
                    Level3.InnerText = sboConsultaAddenda_03.Fields.Item("U_EAN_Receptor").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("contactInformation")
                    Level4 = XmlDoc.CreateElement("personOrDepartmentName")
                    Level5 = XmlDoc.CreateElement("text")
                    'Level5.InnerText = "001"
                    Level4.AppendChild(Level5)
                    Level3.AppendChild(Level4)
                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("seller")

                    Level3 = XmlDoc.CreateElement("gln")
                    Level3.InnerText = sboConsultaAddenda_03.Fields.Item("U_EAN_Proveedor").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 12 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("alternatePartyIdentification")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("GlblLocNum").Value.ToString.Trim

                    attr = XmlDoc.CreateAttribute("type")
                    Level3.Attributes.Append(attr)
                    Level3.SetAttribute(attr.Name, "SELLER_ASSIGNED_IDENTIFIER_FOR_A_PARTY")
                    'Level3.InnerText = "10924"

                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)
                    'sboConsultaAddenda_04
                    Level2 = XmlDoc.CreateElement("shipTo")
                    Level3 = XmlDoc.CreateElement("gln")
                    Level3.InnerText = sboConsultaAddenda_04.Fields.Item("GlblLocNum").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("nameAndAddress")

                    Level4 = XmlDoc.CreateElement("name")
                    Level4.InnerText = "Tiendas Chedraui S.A. de C.V."
                    Level3.AppendChild(Level4)

                    Level4 = XmlDoc.CreateElement("streetAddressOne")
                    Level4.InnerText = sboConsultaAddenda_04.Fields.Item("Street").Value.ToString.Trim
                    Level3.AppendChild(Level4)

                    Level4 = XmlDoc.CreateElement("city")
                    Level4.InnerText = sboConsultaAddenda_04.Fields.Item("City").Value.ToString.Trim
                    Level3.AppendChild(Level4)

                    Level4 = XmlDoc.CreateElement("postalCode")
                    Level4.InnerText = sboConsultaAddenda_04.Fields.Item("ZipCode").Value.ToString.Trim
                    Level3.AppendChild(Level4)

                    Level2.AppendChild(Level3)
                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("currency")

                    attr = XmlDoc.CreateAttribute("currencyISOCode")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, sboConsultaAddenda_04.Fields.Item("DocCur").Value.ToString.Trim)

                    Level3 = XmlDoc.CreateElement("currencyFunction")
                    Level3.InnerText = "BILLING_CURRENCY"
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("rateOfChange")
                    Level3.InnerText = "1.0000"
                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    'Level2 = XmlDoc.CreateElement("paymentTerms")

                    'attr = XmlDoc.CreateAttribute("PaymentTermsRelationTime")
                    'Level2.Attributes.Append(attr)
                    'Level2.SetAttribute(attr.Name, "REFERENCE_AFTER")

                    'attr = XmlDoc.CreateAttribute("paymentTermsEvent")
                    'Level2.Attributes.Append(attr)
                    'Level2.SetAttribute(attr.Name, "DATE_OF_INVOICE")

                    'Level3 = XmlDoc.CreateElement("netPayment")

                    'attr = XmlDoc.CreateAttribute("netPaymentTermsType")
                    'Level3.Attributes.Append(attr)
                    'Level3.SetAttribute(attr.Name, "BASIC_NET")

                    'Level4 = XmlDoc.CreateElement("paymentTimePeriod")

                    'Level5 = XmlDoc.CreateElement("timePeriodDue")

                    'attr = XmlDoc.CreateAttribute("timePeriod")
                    'Level5.Attributes.Append(attr)
                    'Level5.SetAttribute(attr.Name, "DAYS")

                    'Level6 = XmlDoc.CreateElement("value")
                    'Level6.InnerText = sboConsultaAddenda_01.Fields.Item("ExtraDays").Value.ToString.Trim

                    'Level5.AppendChild(Level6)

                    'Level4.AppendChild(Level5)

                    'Level3.AppendChild(Level4)

                    'Level2.AppendChild(Level3)

                    'Level1.AppendChild(Level2)

                    'Level2 = XmlDoc.CreateElement("shipmentDetail")
                    'Level2.InnerText = "36201"

                    'Level1.AppendChild(Level2)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 13 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    sboConsultaAddenda_02.MoveFirst()

                    For iIndiceAddenda = 0 To sboConsultaAddenda_02.RecordCount - 1
                        Level2 = XmlDoc.CreateElement("lineItem")
                        Level2.InnerText = ""

                        attr = XmlDoc.CreateAttribute("type")
                        Level2.Attributes.Append(attr)
                        Level2.SetAttribute(attr.Name, "SimpleInvoiceLineItemType")

                        attr = XmlDoc.CreateAttribute("number")
                        Level2.Attributes.Append(attr)
                        Level2.SetAttribute(attr.Name, sboConsultaAddenda_02.Fields.Item("VisOrder").Value.ToString.Trim)

                        Level3 = XmlDoc.CreateElement("tradeItemIdentification")



                        Level4 = XmlDoc.CreateElement("gtin")
                        Level4.InnerText = sboConsultaAddenda_02.Fields.Item("SubCatNum").Value.ToString.Trim

                        Level3.AppendChild(Level4)

                        Level2.AppendChild(Level3)

                        'Level3 = XmlDoc.CreateElement("alternateTradeItemIdentification")
                        'Level3.InnerText = "75371"

                        'attr = XmlDoc.CreateAttribute("type")
                        'Level3.Attributes.Append(attr)
                        'Level3.SetAttribute(attr.Name, "BUYER_ASSIGNED")

                        'Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("tradeItemDescriptionInformation")

                        attr = XmlDoc.CreateAttribute("language")
                        Level3.Attributes.Append(attr)
                        Level3.SetAttribute(attr.Name, "ES")

                        Level4 = XmlDoc.CreateElement("longText")
                        Level4.InnerText = sboConsultaAddenda_02.Fields.Item("Dscription").Value.ToString.Trim
                        Level3.AppendChild(Level4)

                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("invoicedQuantity")

                        attr = XmlDoc.CreateAttribute("unitOfMeasure")
                        Level3.Attributes.Append(attr)
                        Level3.SetAttribute(attr.Name, sboConsultaAddenda_02.Fields.Item("U_BXP_CFDI_NOMU").Value.ToString.Trim)

                        Level3.InnerText = sboConsultaAddenda_02.Fields.Item("invoicedQuantity").Value.ToString.Trim

                        Level2.AppendChild(Level3)


                        Level3 = XmlDoc.CreateElement("aditionalQuantity")

                        attr = XmlDoc.CreateAttribute("QuantityType")
                        Level3.Attributes.Append(attr)
                        Level3.SetAttribute(attr.Name, "NUM_CONSUMER_UNITS")

                        'Level3.InnerText = 12 'sboConsultaAddenda_02.Fields.Item("invoicedQuantity").Value.ToString.Trim

                        Level3.InnerText = sboConsultaAddenda_02.Fields.Item("BaseQty").Value.ToString.Trim
                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("grossPrice")

                        Level4 = XmlDoc.CreateElement("Amount")
                        Level4.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_02.Fields.Item("grossPrice").Value.ToString.Trim, sError)
                        'Level4.InnerText = sboConsultaAddenda_02.Fields.Item("grossPrice").Value.ToString.Trim

                        Level3.AppendChild(Level4)

                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("netPrice")

                        Level4 = XmlDoc.CreateElement("Amount")
                        Level4.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_02.Fields.Item("netPrice").Value.ToString.Trim, sError)
                        'Level4.InnerText = sboConsultaAddenda_02.Fields.Item("grossPrice").Value.ToString.Trim

                        Level3.AppendChild(Level4)

                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("tradeItemTaxInformation")

                        Level4 = XmlDoc.CreateElement("taxTypeDescription")
                        Level4.InnerText = "VAT"

                        Level3.AppendChild(Level4)

                        Level4 = XmlDoc.CreateElement("tradeItemTaxAmount")

                        Level5 = XmlDoc.CreateElement("taxPercentage")

                        Level5.InnerText = sboConsultaAddenda_02.Fields.Item("taxPercentage").Value.ToString.Trim

                        Level4.AppendChild(Level5)

                        Level5 = XmlDoc.CreateElement("taxAmount")

                        Level5.InnerText = sboConsultaAddenda_02.Fields.Item("taxAmount").Value.ToString.Trim

                        Level4.AppendChild(Level5)

                        Level3.AppendChild(Level4)

                        Level4 = XmlDoc.CreateElement("taxCategory")
                        Level4.InnerText = "TRANSFERIDO"
                        Level3.AppendChild(Level4)
                        'attr = XmlDoc.CreateAttribute("type")
                        'Level4.Attributes.Append(attr)
                        'Level4.SetAttribute(attr.Name, "ON")

                        Level2.AppendChild(Level3)


                        '---------------------------------------------------------------------------------

                        Level3 = XmlDoc.CreateElement("tradeItemTaxInformation")

                        Level4 = XmlDoc.CreateElement("taxTypeDescription")
                        Level4.InnerText = "GST"

                        Level3.AppendChild(Level4)

                        Level4 = XmlDoc.CreateElement("tradeItemTaxAmount")

                        Level5 = XmlDoc.CreateElement("taxPercentage")

                        Level5.InnerText = "0.00"

                        Level4.AppendChild(Level5)

                        Level5 = XmlDoc.CreateElement("taxAmount")

                        Level5.InnerText = "0.00"

                        Level4.AppendChild(Level5)

                        Level3.AppendChild(Level4)

                        Level4 = XmlDoc.CreateElement("taxCategory")
                        Level4.InnerText = "TRANSFERIDO"
                        Level3.AppendChild(Level4)
                        'attr = XmlDoc.CreateAttribute("type")
                        'Level4.Attributes.Append(attr)
                        'Level4.SetAttribute(attr.Name, "ON")

                        Level2.AppendChild(Level3)


                        '---------------------------------------------------------------------------------

                        Level3 = XmlDoc.CreateElement("totalLineAmount")

                        Level4 = XmlDoc.CreateElement("grossAmount")

                        Level5 = XmlDoc.CreateElement("Amount")
                        Level5.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_02.Fields.Item("LineTotal").Value.ToString.Trim, sError)
                        'Level5.InnerText = sboConsultaAddenda_02.Fields.Item("LineTotal").Value.ToString.Trim

                        Level4.AppendChild(Level5)

                        Level3.AppendChild(Level4)

                        Level4 = XmlDoc.CreateElement("netAmount")

                        Level5 = XmlDoc.CreateElement("Amount")
                        Level5.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_02.Fields.Item("LineTotal").Value.ToString.Trim, sError)
                        'Level5.InnerText = sboConsultaAddenda_02.Fields.Item("LineTotal").Value.ToString.Trim

                        Level4.AppendChild(Level5)

                        Level3.AppendChild(Level4)


                        Level2.AppendChild(Level3)

                        Level1.AppendChild(Level2)

                        sboConsultaAddenda_02.MoveNext()

                    Next

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 14 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level2 = XmlDoc.CreateElement("totalAmount")

                    Level3 = XmlDoc.CreateElement("Amount")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("BaseAmount").Value.ToString.Trim, sError)
                    'Level3.InnerText = sboConsultaAddenda_01.Fields.Item("BaseAmount").Value.ToString.Trim

                    Level2.AppendChild(Level3)
                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("TotalAllowanceCharge")

                    attr = XmlDoc.CreateAttribute("allowanceOrChargeType")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, "ALLOWANCE")

                    Level3 = XmlDoc.CreateElement("Amount")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, "0.00", sError)
                    'Level3.InnerText = sboConsultaAddenda_01.Fields.Item("BaseAmount").Value.ToString.Trim

                    Level2.AppendChild(Level3)
                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("baseAmount")

                    Level3 = XmlDoc.CreateElement("Amount")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("BaseAmount").Value.ToString.Trim, sError)
                    'Level3.InnerText = sboConsultaAddenda_01.Fields.Item("BaseAmount").Value.ToString.Trim

                    Level2.AppendChild(Level3)
                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("tax")

                    attr = XmlDoc.CreateAttribute("type")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, "VAT")

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 15 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("taxPercentage")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("TaxRate").Value.ToString.Trim, sError)
                    'Level3.InnerText = sboConsultaAddenda_01.Fields.Item("TaxRate").Value.ToString.Trim

                    Level2.AppendChild(Level3)



                    Funciones.Genericas.MostrarMensaje("Addenda CMX 16 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("taxAmount")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("taxAmount").Value.ToString.Trim, sError)
                    'Level3.InnerText = sboConsultaAddenda_01.Fields.Item("taxAmount").Value.ToString.Trim

                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("taxCategory")
                    Level3.InnerText = "TRANSFERIDO"

                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("tax")

                    attr = XmlDoc.CreateAttribute("type")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, "GST")

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 15 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("taxPercentage")
                    Level3.InnerText = "0.00"
                    'Level3.InnerText = sboConsultaAddenda_01.Fields.Item("TaxRate").Value.ToString.Trim

                    Level2.AppendChild(Level3)



                    Funciones.Genericas.MostrarMensaje("Addenda CMX 16 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("taxAmount")
                    Level3.InnerText = "0.00"
                    'Level3.InnerText = sboConsultaAddenda_01.Fields.Item("taxAmount").Value.ToString.Trim

                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("taxCategory")
                    Level3.InnerText = "TRANSFERIDO"

                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("payableAmount")

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 17 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("Amount")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("DocTotal").Value.ToString.Trim, sError)
                    'Level3.InnerText = sboConsultaAddenda_01.Fields.Item("DocTotal").Value.ToString.Trim

                    Level2.AppendChild(Level3)
                    Level1.AppendChild(Level2)

                    Level0.AppendChild(Level1)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 18 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    XmlDoc.DocumentElement.AppendChild(Level0)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 18 - " + sDirectorioXML, Variables.Globales.FormasMensajes.BarraEstado)

                    XmlDoc.Save(sDirectorioXML)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 19 - ", Variables.Globales.FormasMensajes.BarraEstado)

                End If

                If Addenda = "GRC" Then

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 1 - " + sDirectorioXMLTemp, Variables.Globales.FormasMensajes.BarraEstado)

                    sDirectorioXML = sDirectorioXML.Replace("SAT", "GrupoControl")
                    sRuta = sRuta.Replace("SAT", "GrupoControl")

                    If Not Directory.Exists(sRuta) Then
                        Directory.CreateDirectory(sRuta)
                    End If
                    'Funciones.Genericas.MostrarMensaje("Addenda CMX 1 - " + sDirectorioXMLTemp, Variables.Globales.FormasMensajes.BarraEstado)

                    'sDirectorioXML = sDirectorioXML.Replace("SAT", "CHEDRAUI")

                    Dim XmlDoc As XmlDocument = New XmlDocument
                    Dim Level0 As XmlElement = Nothing
                    Dim Level1 As XmlElement = Nothing
                    Dim Level2 As XmlElement = Nothing
                    Dim Level3 As XmlElement = Nothing
                    Dim Level4 As XmlElement = Nothing
                    Dim Level5 As XmlElement = Nothing
                    Dim Level6 As XmlElement = Nothing

                    Dim attr As XmlAttribute = Nothing

                    If File.Exists(sDirectorioXML) Then
                        File.Delete(sDirectorioXML)
                    End If

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 2 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Funciones.Genericas.MostrarMensaje("Generar Ruta Timbrado - " + sDirectorioXMLTemp, Variables.Globales.FormasMensajes.BarraEstado)
                    Funciones.Genericas.MostrarMensaje("Generar Ruta Addenda - " + sDirectorioXML, Variables.Globales.FormasMensajes.BarraEstado)

                    XmlDoc.Load(sDirectorioXMLTemp)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 3 - ", Variables.Globales.FormasMensajes.BarraEstado)


                    Select Case Variables.Globales.DI_API.DbServerType
                        Case BoDataServerTypes.dst_HANADB
                            sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_CMX_01.sql")
                        Case Else
                            sQuery.Value = String.Empty   'Agregar consulta SQL
                    End Select

                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)
                    sQuery.Value = sQuery.Value.Replace("@TO", sTipo)

                    sboConsultaAddenda_01 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_01.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)
                    sboConsultaAddenda_01.MoveFirst()



                    'sboConsultaAddenda_01 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                    'sboConsultaAddenda_01.DoQuery(sQuery)

                    'sboConsultaAddenda_01.MoveFirst()

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 4 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Select Case Variables.Globales.DI_API.DbServerType
                        Case BoDataServerTypes.dst_HANADB
                            sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_CMX_02.sql")
                        Case Else
                            sQuery.Value = String.Empty   'Agregar consulta SQL
                    End Select

                    sQuery.Value = sQuery.Value.Replace("@TO", sTipo)
                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                    sboConsultaAddenda_02 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_02.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)
                    sboConsultaAddenda_02.MoveFirst()

                    sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_Addenda_01.sql")

                    sQuery.Value = sQuery.Value.Replace("@TO", sTipo)
                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                    sboConsultaAddenda_03 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_03.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    sboConsultaAddenda_03.MoveFirst()

                    sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_CMX_03.sql")

                    sQuery.Value = sQuery.Value.Replace("@TO", sTipo)
                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                    sboConsultaAddenda_04 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_04.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    sboConsultaAddenda_04.MoveFirst()

                    'sboConsultaAddenda_02 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    'sboConsultaAddenda_02.DoQuery(sQuery)

                    'sboConsultaAddenda_02.MoveFirst()

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 5 - ", Variables.Globales.FormasMensajes.BarraEstado)


                    Level0 = XmlDoc.CreateElement("cfdi:Addenda", "http://www.sat.gob.mx/cfd/4")
                    Level0 = XmlDoc.CreateElement("cfdi", "Addenda", "http://www.sat.gob.mx/cfd/4")

                    'Level0 = XmlDoc.CreateElement("cfdi: Addenda", "http://www.sat.gob.mx/cfd/4")
                    'Level0 = XmlDoc.CreateElement("cfdi", "Addenda", "http://www.sat.gob.mx/cfd/4")
                    Level1 = XmlDoc.CreateElement("requestForPayment")

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 6 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Dim mes As String = CStr(CDate(sboConsultaAddenda_01.Fields.Item("DocDate").Value.ToString.Trim).Month)
                    Dim dia As String = CStr(CDate(sboConsultaAddenda_01.Fields.Item("DocDate").Value.ToString.Trim).Day)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 7 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    If mes.Length = 1 Then
                        mes = "0" + mes
                    End If

                    If dia.Length = 1 Then
                        dia = "0" + dia
                    End If

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 8 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    attr = XmlDoc.CreateAttribute("DeliveryDate")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, CStr(CDate(sboConsultaAddenda_01.Fields.Item("DocDate").Value.ToString.Trim).Year) + "-" + mes + "-" + dia)

                    attr = XmlDoc.CreateAttribute("documentStatus")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, "ORIGINAL")

                    attr = XmlDoc.CreateAttribute("documentStructureVersion")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, "AMC7.1")

                    attr = XmlDoc.CreateAttribute("contentVersion")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, "1.3.1")

                    attr = XmlDoc.CreateAttribute("type")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, "SimpleInvoiceType")

                    Level2 = XmlDoc.CreateElement("requestForPaymentIdentification")

                    Level3 = XmlDoc.CreateElement("entityType")
                    Level3.InnerText = "INVOICE"
                    Level2.AppendChild(Level3)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 9 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("uniqueCreatorIdentification")
                    Level3.InnerText = CStr(sboConsultaAddenda_01.Fields.Item("SeriesName").Value.ToString.Trim) + CStr(sboConsultaAddenda_01.Fields.Item("DocNum").Value.ToString.Trim)
                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)


                    Level2 = XmlDoc.CreateElement("specialInstruction")

                    attr = XmlDoc.CreateAttribute("code")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, "ZZZ")

                    Level3 = XmlDoc.CreateElement("text")
                    Dim DocTotalLetra As String = CantidadALetras(CDbl(sboConsultaAddenda_01.Fields.Item("DocTotal").Value.ToString.Trim), "M.N.")
                    Level3.InnerText = DocTotalLetra '"MIL SETECIENTOS SESENTA 88/100 M.N."
                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("specialInstruction")

                    attr = XmlDoc.CreateAttribute("code")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, "AAB")

                    Level3 = XmlDoc.CreateElement("text")
                    Level3.InnerText = "PAGO EN PARCIALIDADES DIAS PAGO " + sboConsultaAddenda_01.Fields.Item("ExtraDays").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("orderIdentification")

                    Level3 = XmlDoc.CreateElement("referenceIdentification")

                    attr = XmlDoc.CreateAttribute("type")
                    Level3.Attributes.Append(attr)
                    Level3.SetAttribute(attr.Name, "ON")

                    Level3.InnerText = sboConsultaAddenda_03.Fields.Item("OrdenDeCompra").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 10 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("ReferenceDate")
                    Level3.InnerText = CStr(CDate(sboConsultaAddenda_01.Fields.Item("DocDate").Value.ToString.Trim).Year) + "-" + mes + "-" + dia
                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    'Funciones.Genericas.MostrarMensaje("Addenda CMX 11 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level2 = XmlDoc.CreateElement("AdditionalInformation")
                    Level3 = XmlDoc.CreateElement("referenceIdentification")
                    Level3.InnerText = sboConsultaAddenda_03.Fields.Item("NumeroRemision").Value.ToString.Trim

                    attr = XmlDoc.CreateAttribute("type")
                    Level3.Attributes.Append(attr)
                    Level3.SetAttribute(attr.Name, "ATZ")

                    Level2.AppendChild(Level3)
                    Level1.AppendChild(Level2)


                    Level2 = XmlDoc.CreateElement("buyer")

                    Level3 = XmlDoc.CreateElement("gln")
                    Level3.InnerText = "" 'sboConsultaAddenda_03.Fields.Item("U_EAN_Receptor").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("contactInformation")
                    Level4 = XmlDoc.CreateElement("personOrDepartmentName")
                    Level5 = XmlDoc.CreateElement("text")
                    'Level5.InnerText = "001"
                    Level4.AppendChild(Level5)
                    Level3.AppendChild(Level4)
                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("seller")

                    Level3 = XmlDoc.CreateElement("gln")
                    Level3.InnerText = sboConsultaAddenda_03.Fields.Item("U_EAN_Proveedor").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 12 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("alternatePartyIdentification")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("GlblLocNum").Value.ToString.Trim

                    attr = XmlDoc.CreateAttribute("type")
                    Level3.Attributes.Append(attr)
                    Level3.SetAttribute(attr.Name, "SELLER_ASSIGNED_IDENTIFIER_FOR_A_PARTY")
                    'Level3.InnerText = "10924"

                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)
                    'sboConsultaAddenda_04
                    Level2 = XmlDoc.CreateElement("shipTo")
                    Level3 = XmlDoc.CreateElement("gln")
                    Level3.InnerText = sboConsultaAddenda_03.Fields.Item("U_EAN_Receptor").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 12 1 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("nameAndAddress")

                    Level4 = XmlDoc.CreateElement("name")
                    Level4.InnerText = "Grupo Comercial Dsw, S.A de C.V."
                    Level3.AppendChild(Level4)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 12 2 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level4 = XmlDoc.CreateElement("streetAddressOne")
                    Level4.InnerText = sboConsultaAddenda_04.Fields.Item("Street").Value.ToString.Trim
                    Level3.AppendChild(Level4)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 12 3 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level4 = XmlDoc.CreateElement("city")
                    Level4.InnerText = sboConsultaAddenda_04.Fields.Item("City").Value.ToString.Trim
                    Level3.AppendChild(Level4)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 12 4 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level4 = XmlDoc.CreateElement("postalCode")
                    Level4.InnerText = sboConsultaAddenda_04.Fields.Item("ZipCode").Value.ToString.Trim
                    Level3.AppendChild(Level4)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 12 5 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level2.AppendChild(Level3)
                    Level1.AppendChild(Level2)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 12 6 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 12 7 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level2 = XmlDoc.CreateElement("InvoiceCreator")
                    Level3 = XmlDoc.CreateElement("gln")
                    Level3.InnerText = "7504014731002"
                    Level2.AppendChild(Level3)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 12 8 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("alternatePartyIdentification")
                    Level3.InnerText = "GCD170101GS6"

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 12 9 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    attr = XmlDoc.CreateAttribute("type")
                    Level3.Attributes.Append(attr)
                    Level3.SetAttribute(attr.Name, "IA")

                    Level2.AppendChild(Level3)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 12 10 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("nameAndAddress")

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 12 11 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level4 = XmlDoc.CreateElement("name")
                    Level4.InnerText = "BEST TRADING SA DE CV"
                    Level3.AppendChild(Level4)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 12 12 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level4 = XmlDoc.CreateElement("streetAddressOne")
                    Level4.InnerText = "PRESA SALINILLAS 370 504 COL. IRRIG"
                    Level3.AppendChild(Level4)

                    Level4 = XmlDoc.CreateElement("city")
                    Level4.InnerText = "MIGUEL HIDALGO"
                    Level3.AppendChild(Level4)

                    Level4 = XmlDoc.CreateElement("postalCode")
                    Level4.InnerText = "11500"
                    Level3.AppendChild(Level4)

                    Level2.AppendChild(Level3)
                    Level1.AppendChild(Level2)



                    Level2 = XmlDoc.CreateElement("currency")

                    attr = XmlDoc.CreateAttribute("currencyISOCode")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, sboConsultaAddenda_04.Fields.Item("DocCur").Value.ToString.Trim)

                    Level3 = XmlDoc.CreateElement("currencyFunction")
                    Level3.InnerText = "BILLING_CURRENCY"
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("rateOfChange")
                    Level3.InnerText = "1.0000"
                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("paymentTerms")

                    attr = XmlDoc.CreateAttribute("PaymentTermsRelationTime")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, "REFERENCE_AFTER")

                    attr = XmlDoc.CreateAttribute("paymentTermsEvent")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, "DATE_OF_INVOICE")

                    Level3 = XmlDoc.CreateElement("netPayment")

                    attr = XmlDoc.CreateAttribute("netPaymentTermsType")
                    Level3.Attributes.Append(attr)
                    Level3.SetAttribute(attr.Name, "BASIC_NET")

                    Level4 = XmlDoc.CreateElement("paymentTimePeriod")

                    Level5 = XmlDoc.CreateElement("timePeriodDue")

                    attr = XmlDoc.CreateAttribute("timePeriod")
                    Level5.Attributes.Append(attr)
                    Level5.SetAttribute(attr.Name, "DAYS")

                    Level6 = XmlDoc.CreateElement("value")
                    Level6.InnerText = sboConsultaAddenda_01.Fields.Item("ExtraDays").Value.ToString.Trim

                    Level5.AppendChild(Level6)

                    Level4.AppendChild(Level5)

                    Level3.AppendChild(Level4)

                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    'Level2 = XmlDoc.CreateElement("shipmentDetail")
                    'Level2.InnerText = "36201"

                    'Level1.AppendChild(Level2)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 13 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    For iIndiceAddenda = 0 To sboConsultaAddenda_02.RecordCount - 1
                        Level2 = XmlDoc.CreateElement("lineItem")
                        Level2.InnerText = ""

                        attr = XmlDoc.CreateAttribute("type")
                        Level2.Attributes.Append(attr)
                        Level2.SetAttribute(attr.Name, "SimpleInvoiceLineItemType")

                        attr = XmlDoc.CreateAttribute("number")
                        Level2.Attributes.Append(attr)
                        Level2.SetAttribute(attr.Name, sboConsultaAddenda_02.Fields.Item("VisOrder").Value.ToString.Trim)

                        Level3 = XmlDoc.CreateElement("tradeItemIdentification")



                        Level4 = XmlDoc.CreateElement("gtin")
                        Level4.InnerText = "" 'sboConsultaAddenda_02.Fields.Item("gtin").Value.ToString.Trim

                        Level3.AppendChild(Level4)

                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("alternateTradeItemIdentification")
                        'Level3.InnerText = "75371"

                        attr = XmlDoc.CreateAttribute("type")
                        Level3.Attributes.Append(attr)
                        Level3.SetAttribute(attr.Name, "BUYER_ASSIGNED")

                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("tradeItemDescriptionInformation")

                        'attr = XmlDoc.CreateAttribute("language")
                        'Level3.Attributes.Append(attr)
                        'Level3.SetAttribute(attr.Name, "ES")

                        Level4 = XmlDoc.CreateElement("longText")
                        Level4.InnerText = "" 'sboConsultaAddenda_02.Fields.Item("Dscription").Value.ToString.Trim
                        Level3.AppendChild(Level4)

                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("invoicedQuantity")

                        attr = XmlDoc.CreateAttribute("unitOfMeasure")
                        Level3.Attributes.Append(attr)
                        'Level3.SetAttribute(attr.Name, sboConsultaAddenda_02.Fields.Item("unitOfMeasure").Value.ToString.Trim)
                        Level3.SetAttribute(attr.Name, "")

                        'Level3.InnerText = sboConsultaAddenda_02.Fields.Item("invoicedQuantity").Value.ToString.Trim

                        Level2.AppendChild(Level3)


                        'Level3 = XmlDoc.CreateElement("invoicedQuantity")

                        'attr = XmlDoc.CreateAttribute("QuantityType")
                        'Level3.Attributes.Append(attr)
                        'Level3.SetAttribute(attr.Name, "NUM_CONSUMER_UNITS")

                        'Level3.InnerText = 1 'sboConsultaAddenda_02.Fields.Item("invoicedQuantity").Value.ToString.Trim

                        'Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("grossPrice")

                        Level4 = XmlDoc.CreateElement("Amount")
                        Level4.InnerText = "" 'Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_02.Fields.Item("grossPrice").Value.ToString.Trim, sError)
                        'Level4.InnerText = sboConsultaAddenda_02.Fields.Item("grossPrice").Value.ToString.Trim

                        Level3.AppendChild(Level4)

                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("netPrice")

                        Level4 = XmlDoc.CreateElement("Amount")
                        Level4.InnerText = "" 'Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_02.Fields.Item("netPrice").Value.ToString.Trim, sError)
                        'Level4.InnerText = sboConsultaAddenda_02.Fields.Item("grossPrice").Value.ToString.Trim

                        Level3.AppendChild(Level4)

                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("AdditionalInformation")

                        Level4 = XmlDoc.CreateElement("referenceIdentification")
                        Level4.InnerText = sboConsultaAddenda_03.Fields.Item("OrdenDeCompra").Value.ToString.Trim

                        attr = XmlDoc.CreateAttribute("type")
                        Level4.Attributes.Append(attr)
                        Level4.SetAttribute(attr.Name, "ON")

                        Level3.AppendChild(Level4)

                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("totalLineAmount")

                        Level4 = XmlDoc.CreateElement("grossAmount")

                        Level5 = XmlDoc.CreateElement("Amount")
                        Level5.InnerText = "" 'Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_02.Fields.Item("LineTotal").Value.ToString.Trim, sError)
                        'Level5.InnerText = sboConsultaAddenda_02.Fields.Item("LineTotal").Value.ToString.Trim

                        Level4.AppendChild(Level5)

                        Level3.AppendChild(Level4)

                        Level4 = XmlDoc.CreateElement("netAmount")

                        Level5 = XmlDoc.CreateElement("Amount")
                        Level5.InnerText = "" 'Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_02.Fields.Item("LineTotal").Value.ToString.Trim, sError)
                        'Level5.InnerText = sboConsultaAddenda_02.Fields.Item("LineTotal").Value.ToString.Trim

                        Level4.AppendChild(Level5)

                        Level3.AppendChild(Level4)


                        Level2.AppendChild(Level3)

                        Level1.AppendChild(Level2)

                    Next

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 14 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level2 = XmlDoc.CreateElement("totalAmount")

                    Level3 = XmlDoc.CreateElement("Amount")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("BaseAmount").Value.ToString.Trim, sError)
                    'Level3.InnerText = sboConsultaAddenda_01.Fields.Item("BaseAmount").Value.ToString.Trim

                    Level2.AppendChild(Level3)
                    Level1.AppendChild(Level2)

                    'Level2 = XmlDoc.CreateElement("TotalAllowanceCharge")

                    'attr = XmlDoc.CreateAttribute("allowanceOrChargeType")
                    'Level2.Attributes.Append(attr)
                    'Level2.SetAttribute(attr.Name, "ALLOWANCE")

                    'Level3 = XmlDoc.CreateElement("Amount")
                    'Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, "0.00", sError)
                    ''Level3.InnerText = sboConsultaAddenda_01.Fields.Item("BaseAmount").Value.ToString.Trim

                    'Level2.AppendChild(Level3)
                    'Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("baseAmount")

                    Level3 = XmlDoc.CreateElement("Amount")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("BaseAmount").Value.ToString.Trim, sError)
                    'Level3.InnerText = sboConsultaAddenda_01.Fields.Item("BaseAmount").Value.ToString.Trim

                    Level2.AppendChild(Level3)
                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("tax")

                    attr = XmlDoc.CreateAttribute("type")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, "VAT")

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 15 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("taxPercentage")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("TaxRate").Value.ToString.Trim, sError)
                    'Level3.InnerText = sboConsultaAddenda_01.Fields.Item("TaxRate").Value.ToString.Trim

                    Level2.AppendChild(Level3)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 16 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("taxAmount")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("taxAmount").Value.ToString.Trim, sError)
                    'Level3.InnerText = sboConsultaAddenda_01.Fields.Item("taxAmount").Value.ToString.Trim

                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("taxCategory")
                    Level3.InnerText = "TRANSFERIDO"

                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("payableAmount")

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 17 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("Amount")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("DocTotal").Value.ToString.Trim, sError)
                    'Level3.InnerText = sboConsultaAddenda_01.Fields.Item("DocTotal").Value.ToString.Trim

                    Level2.AppendChild(Level3)
                    Level1.AppendChild(Level2)

                    Level0.AppendChild(Level1)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 18 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    XmlDoc.DocumentElement.AppendChild(Level0)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 18 - " + sDirectorioXML, Variables.Globales.FormasMensajes.BarraEstado)

                    XmlDoc.Save(sDirectorioXML)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 19 - ", Variables.Globales.FormasMensajes.BarraEstado)

                End If

                If Addenda = "CPP" Then

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 1 - " + sDirectorioXMLTemp, Variables.Globales.FormasMensajes.BarraEstado)

                    sDirectorioXML = sDirectorioXML.Replace("SAT", "Coppel")
                    sRuta = sRuta.Replace("SAT", "Coppel")

                    If Not Directory.Exists(sRuta) Then
                        Directory.CreateDirectory(sRuta)
                    End If

                    'Funciones.Genericas.MostrarMensaje("Addenda CMX 1 - " + sDirectorioXMLTemp, Variables.Globales.FormasMensajes.BarraEstado)

                    'sDirectorioXML = sDirectorioXML.Replace("SAT", "CHEDRAUI")

                    Dim XmlDoc As XmlDocument = New XmlDocument
                    Dim Level0 As XmlElement = Nothing
                    Dim Level1 As XmlElement = Nothing
                    Dim Level2 As XmlElement = Nothing
                    Dim Level3 As XmlElement = Nothing
                    Dim Level4 As XmlElement = Nothing
                    Dim Level5 As XmlElement = Nothing
                    Dim Level6 As XmlElement = Nothing

                    Dim attr As XmlAttribute = Nothing

                    If File.Exists(sDirectorioXML) Then
                        File.Delete(sDirectorioXML)
                    End If

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 2 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Funciones.Genericas.MostrarMensaje("Generar Ruta Timbrado - " + sDirectorioXMLTemp, Variables.Globales.FormasMensajes.BarraEstado)
                    Funciones.Genericas.MostrarMensaje("Generar Ruta Addenda - " + sDirectorioXML, Variables.Globales.FormasMensajes.BarraEstado)

                    XmlDoc.Load(sDirectorioXMLTemp)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 3 - ", Variables.Globales.FormasMensajes.BarraEstado)


                    Select Case Variables.Globales.DI_API.DbServerType
                        Case BoDataServerTypes.dst_HANADB
                            sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_CMX_01.sql")
                        Case Else
                            sQuery.Value = String.Empty   'Agregar consulta SQL
                    End Select

                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)
                    sQuery.Value = sQuery.Value.Replace("@TO", sTipo)

                    sboConsultaAddenda_01 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_01.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)
                    sboConsultaAddenda_01.MoveFirst()



                    'sboConsultaAddenda_01 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                    'sboConsultaAddenda_01.DoQuery(sQuery)

                    'sboConsultaAddenda_01.MoveFirst()

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 4 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Select Case Variables.Globales.DI_API.DbServerType
                        Case BoDataServerTypes.dst_HANADB
                            sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_CMX_02.sql")
                        Case Else
                            sQuery.Value = String.Empty   'Agregar consulta SQL
                    End Select

                    sQuery.Value = sQuery.Value.Replace("@TO", sTipo)
                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                    sboConsultaAddenda_02 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_02.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)
                    sboConsultaAddenda_02.MoveFirst()

                    sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_Addenda_01.sql")

                    sQuery.Value = sQuery.Value.Replace("@TO", sTipo)
                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                    sboConsultaAddenda_03 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_03.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    sboConsultaAddenda_03.MoveFirst()

                    sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_CMX_04.sql")

                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                    sboConsultaAddenda_04 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_04.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    sboConsultaAddenda_04.MoveFirst()

                    'sboConsultaAddenda_02 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    'sboConsultaAddenda_02.DoQuery(sQuery)

                    'sboConsultaAddenda_02.MoveFirst()

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 5 - ", Variables.Globales.FormasMensajes.BarraEstado)


                    Level0 = XmlDoc.CreateElement("cfdi:Addenda", "http://www.sat.gob.mx/cfd/4")
                    Level0 = XmlDoc.CreateElement("cfdi", "Addenda", "http://www.sat.gob.mx/cfd/4")

                    'Level0 = XmlDoc.CreateElement("cfdi: Addenda", "http://www.sat.gob.mx/cfd/4")
                    'Level0 = XmlDoc.CreateElement("cfdi", "Addenda", "http://www.sat.gob.mx/cfd/4")
                    Level1 = XmlDoc.CreateElement("requestForPayment")

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 6 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Dim mes As String = CStr(CDate(sboConsultaAddenda_01.Fields.Item("DocDate").Value.ToString.Trim).Month)
                    Dim dia As String = CStr(CDate(sboConsultaAddenda_01.Fields.Item("DocDate").Value.ToString.Trim).Day)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 7 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    If mes.Length = 1 Then
                        mes = "0" + mes
                    End If

                    If dia.Length = 1 Then
                        dia = "0" + dia
                    End If

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 8 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    attr = XmlDoc.CreateAttribute("DeliveryDate")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, CStr(CDate(sboConsultaAddenda_01.Fields.Item("DocDate").Value.ToString.Trim).Year) + "-" + mes + "-" + dia)

                    attr = XmlDoc.CreateAttribute("documentStatus")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, "ORIGINAL")

                    attr = XmlDoc.CreateAttribute("documentStructureVersion")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, "CPLR1.0")

                    attr = XmlDoc.CreateAttribute("contentVersion")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, "1.0")

                    attr = XmlDoc.CreateAttribute("type")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, "SimpleInvoiceType")

                    Level2 = XmlDoc.CreateElement("requestForPaymentIdentification")

                    Level3 = XmlDoc.CreateElement("entityType")
                    Level3.InnerText = "INVOICE"
                    Level2.AppendChild(Level3)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 9 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("uniqueCreatorIdentification")
                    Level3.InnerText = CStr(sboConsultaAddenda_01.Fields.Item("SeriesName").Value.ToString.Trim) + CStr(sboConsultaAddenda_01.Fields.Item("DocNum").Value.ToString.Trim)
                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)


                    'Level2 = XmlDoc.CreateElement("specialInstruction")

                    'attr = XmlDoc.CreateAttribute("code")
                    'Level2.Attributes.Append(attr)
                    'Level2.SetAttribute(attr.Name, "ZZZ")

                    'Level3 = XmlDoc.CreateElement("text")
                    'Dim DocTotalLetra As String = CantidadALetras(CDbl(sboConsultaAddenda_01.Fields.Item("DocTotal").Value.ToString.Trim), "M.N.")
                    'Level3.InnerText = DocTotalLetra '"MIL SETECIENTOS SESENTA 88/100 M.N."
                    'Level2.AppendChild(Level3)

                    'Level1.AppendChild(Level2)



                    Level2 = XmlDoc.CreateElement("orderIdentification")

                    Level3 = XmlDoc.CreateElement("referenceIdentification")

                    attr = XmlDoc.CreateAttribute("type")
                    Level3.Attributes.Append(attr)
                    Level3.SetAttribute(attr.Name, "ON")

                    Level3.InnerText = sboConsultaAddenda_03.Fields.Item("OrdenDeCompra").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 10 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("ReferenceDate")
                    Level3.InnerText = CStr(CDate(sboConsultaAddenda_01.Fields.Item("DocDate").Value.ToString.Trim).Year) + "-" + mes + "-" + dia
                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    'Funciones.Genericas.MostrarMensaje("Addenda CMX 11 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    'Level2 = XmlDoc.CreateElement("AdditionalInformation")
                    'Level3 = XmlDoc.CreateElement("referenceIdentification")
                    'Level3.InnerText = sboConsultaAddenda_03.Fields.Item("NumeroRemision").Value.ToString.Trim

                    'attr = XmlDoc.CreateAttribute("type")
                    'Level3.Attributes.Append(attr)
                    'Level3.SetAttribute(attr.Name, "IV")

                    'Level2.AppendChild(Level3)
                    'Level1.AppendChild(Level2)


                    'Level2 = XmlDoc.CreateElement("buyer")

                    'Level3 = XmlDoc.CreateElement("gln")
                    'Level3.InnerText = sboConsultaAddenda_03.Fields.Item("U_EAN_Receptor").Value.ToString.Trim
                    'Level2.AppendChild(Level3)

                    'Level3 = XmlDoc.CreateElement("contactInformation")
                    'Level4 = XmlDoc.CreateElement("personOrDepartmentName")
                    'Level5 = XmlDoc.CreateElement("text")
                    ''Level5.InnerText = "001"
                    'Level4.AppendChild(Level5)
                    'Level3.AppendChild(Level4)
                    'Level2.AppendChild(Level3)

                    'Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("seller")

                    Level3 = XmlDoc.CreateElement("gln")
                    Level3.InnerText = sboConsultaAddenda_03.Fields.Item("U_EAN_Proveedor").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 12 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("alternatePartyIdentification")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("GlblLocNum").Value.ToString.Trim

                    attr = XmlDoc.CreateAttribute("type")
                    Level3.Attributes.Append(attr)
                    Level3.SetAttribute(attr.Name, "SELLER_ASSIGNED_IDENTIFIER_FOR_A_PARTY")
                    'Level3.InnerText = "10924"

                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("IndentificaTipoProv")
                    Level3.InnerText = "2"
                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)
                    'sboConsultaAddenda_04
                    Level2 = XmlDoc.CreateElement("shipTo")
                    Level3 = XmlDoc.CreateElement("gln")
                    Level3.InnerText = sboConsultaAddenda_04.Fields.Item("GlblLocNum").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("nameAndAddress")

                    Level4 = XmlDoc.CreateElement("name")
                    Level4.InnerText = sboConsultaAddenda_04.Fields.Item("ADDRESS").Value.ToString.Trim
                    Level3.AppendChild(Level4)

                    Level4 = XmlDoc.CreateElement("streetAddressOne")
                    Level4.InnerText = sboConsultaAddenda_04.Fields.Item("Street").Value.ToString.Trim
                    Level3.AppendChild(Level4)

                    Level4 = XmlDoc.CreateElement("city")
                    Level4.InnerText = sboConsultaAddenda_04.Fields.Item("City").Value.ToString.Trim
                    Level3.AppendChild(Level4)

                    Level4 = XmlDoc.CreateElement("postalCode")
                    Level4.InnerText = sboConsultaAddenda_04.Fields.Item("ZipCode").Value.ToString.Trim
                    Level3.AppendChild(Level4)

                    Level4 = XmlDoc.CreateElement("bodegaEnt")
                    Level4.InnerText = sboConsultaAddenda_04.Fields.Item("U_BXP_ADD_STIEN").Value.ToString.Trim
                    Level3.AppendChild(Level4)

                    Level2.AppendChild(Level3)
                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("currency")

                    attr = XmlDoc.CreateAttribute("currencyISOCode")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, sboConsultaAddenda_04.Fields.Item("DocCur").Value.ToString.Trim)

                    Level3 = XmlDoc.CreateElement("currencyFunction")
                    Level3.InnerText = "BILLING_CURRENCY"
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("rateOfChange")
                    Level3.InnerText = "1.0000"
                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("TotalLotes")
                    Level3 = XmlDoc.CreateElement("cantidad")
                    'U_BXP_ADD_TLOT
                    Level3.InnerText = sboConsultaAddenda_04.Fields.Item("U_BXP_ADD_TLOT").Value.ToString.Trim
                    Level2.AppendChild(Level3)
                    Level1.AppendChild(Level2)
                    'Level2 = XmlDoc.CreateElement("paymentTerms")

                    'attr = XmlDoc.CreateAttribute("PaymentTermsRelationTime")
                    'Level2.Attributes.Append(attr)
                    'Level2.SetAttribute(attr.Name, "REFERENCE_AFTER")

                    'attr = XmlDoc.CreateAttribute("paymentTermsEvent")
                    'Level2.Attributes.Append(attr)
                    'Level2.SetAttribute(attr.Name, "DATE_OF_INVOICE")

                    'Level3 = XmlDoc.CreateElement("netPayment")

                    'attr = XmlDoc.CreateAttribute("netPaymentTermsType")
                    'Level3.Attributes.Append(attr)
                    'Level3.SetAttribute(attr.Name, "BASIC_NET")

                    'Level4 = XmlDoc.CreateElement("paymentTimePeriod")

                    'Level5 = XmlDoc.CreateElement("timePeriodDue")

                    'attr = XmlDoc.CreateAttribute("timePeriod")
                    'Level5.Attributes.Append(attr)
                    'Level5.SetAttribute(attr.Name, "DAYS")

                    'Level6 = XmlDoc.CreateElement("value")
                    'Level6.InnerText = sboConsultaAddenda_01.Fields.Item("ExtraDays").Value.ToString.Trim

                    'Level5.AppendChild(Level6)

                    'Level4.AppendChild(Level5)

                    'Level3.AppendChild(Level4)

                    'Level2.AppendChild(Level3)

                    'Level1.AppendChild(Level2)

                    'Level2 = XmlDoc.CreateElement("shipmentDetail")
                    'Level2.InnerText = "36201"

                    'Level1.AppendChild(Level2)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 13 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    sboConsultaAddenda_02.MoveFirst()

                    For iIndiceAddenda = 0 To sboConsultaAddenda_02.RecordCount - 1
                        Level2 = XmlDoc.CreateElement("lineItem")
                        Level2.InnerText = ""

                        attr = XmlDoc.CreateAttribute("type")
                        Level2.Attributes.Append(attr)
                        Level2.SetAttribute(attr.Name, "SimpleInvoiceLineItemType")

                        attr = XmlDoc.CreateAttribute("number")
                        Level2.Attributes.Append(attr)
                        Level2.SetAttribute(attr.Name, sboConsultaAddenda_02.Fields.Item("VisOrder").Value.ToString.Trim)

                        Level3 = XmlDoc.CreateElement("tradeItemIdentification")



                        Level4 = XmlDoc.CreateElement("gtin")
                        Level4.InnerText = sboConsultaAddenda_02.Fields.Item("gtin").Value.ToString.Trim

                        Level3.AppendChild(Level4)

                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("alternateTradeItemIdentification")
                        Level3.InnerText = sboConsultaAddenda_02.Fields.Item("alternateTradeItemIdentificationnum").Value.ToString.Trim

                        attr = XmlDoc.CreateAttribute("type")
                        Level3.Attributes.Append(attr)
                        Level3.SetAttribute(attr.Name, "BUYER_ASSIGNED")

                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("codigoTallaInternoCop")

                        Level4 = XmlDoc.CreateElement("codigo")
                        Level4.InnerText = sboConsultaAddenda_02.Fields.Item("U_BXP_ADD_CODI").Value.ToString.Trim
                        Level3.AppendChild(Level4)

                        Level4 = XmlDoc.CreateElement("talla")
                        Level4.InnerText = sboConsultaAddenda_02.Fields.Item("U_BXP_ADD_COLO").Value.ToString.Trim
                        Level3.AppendChild(Level4)

                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("tradeItemDescriptionInformation")

                        attr = XmlDoc.CreateAttribute("language")
                        Level3.Attributes.Append(attr)
                        Level3.SetAttribute(attr.Name, "ES")

                        Level4 = XmlDoc.CreateElement("longText")
                        Level4.InnerText = sboConsultaAddenda_02.Fields.Item("Dscription").Value.ToString.Trim
                        Level3.AppendChild(Level4)

                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("invoicedQuantity")

                        attr = XmlDoc.CreateAttribute("unitOfMeasure")
                        Level3.Attributes.Append(attr)
                        Level3.SetAttribute(attr.Name, sboConsultaAddenda_02.Fields.Item("U_BXP_CFDI_NOMU").Value.ToString.Trim)

                        Level3.InnerText = sboConsultaAddenda_02.Fields.Item("invoicedQuantity").Value.ToString.Trim

                        Level2.AppendChild(Level3)


                        'Level3 = XmlDoc.CreateElement("aditionalQuantity")

                        'attr = XmlDoc.CreateAttribute("QuantityType")
                        'Level3.Attributes.Append(attr)
                        'Level3.SetAttribute(attr.Name, "NUM_CONSUMER_UNITS")

                        'Level3.InnerText = 1 'sboConsultaAddenda_02.Fields.Item("invoicedQuantity").Value.ToString.Trim

                        'Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("grossPrice")

                        Level4 = XmlDoc.CreateElement("Amount")
                        Level4.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_02.Fields.Item("PriceBefDi").Value.ToString.Trim, sError)
                        'Level4.InnerText = sboConsultaAddenda_02.Fields.Item("grossPrice").Value.ToString.Trim

                        Level3.AppendChild(Level4)

                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("netPrice")

                        Level4 = XmlDoc.CreateElement("Amount")
                        Level4.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_02.Fields.Item("Price").Value.ToString.Trim, sError)
                        'Level4.InnerText = sboConsultaAddenda_02.Fields.Item("grossPrice").Value.ToString.Trim

                        Level3.AppendChild(Level4)

                        Level2.AppendChild(Level3)

                        'Level3 = XmlDoc.CreateElement("tradeItemTaxInformation")

                        'Level4 = XmlDoc.CreateElement("taxTypeDescription")
                        'Level4.InnerText = "VAT"

                        'Level3.AppendChild(Level4)

                        'Level4 = XmlDoc.CreateElement("tradeItemTaxAmount")

                        'Level5 = XmlDoc.CreateElement("taxPercentage")

                        'Level5.InnerText = sboConsultaAddenda_02.Fields.Item("taxPercentage").Value.ToString.Trim

                        'Level4.AppendChild(Level5)

                        'Level5 = XmlDoc.CreateElement("taxAmount")

                        'Level5.InnerText = sboConsultaAddenda_02.Fields.Item("taxAmount").Value.ToString.Trim

                        'Level4.AppendChild(Level5)

                        'Level3.AppendChild(Level4)

                        'Level4 = XmlDoc.CreateElement("taxCategory")
                        'Level4.InnerText = "TRANSFERIDO"
                        'Level3.AppendChild(Level4)
                        ''attr = XmlDoc.CreateAttribute("type")
                        ''Level4.Attributes.Append(attr)
                        ''Level4.SetAttribute(attr.Name, "ON")

                        'Level2.AppendChild(Level3)


                        '---------------------------------------------------------------------------------

                        'Level3 = XmlDoc.CreateElement("tradeItemTaxInformation")

                        'Level4 = XmlDoc.CreateElement("taxTypeDescription")
                        'Level4.InnerText = "GST"

                        'Level3.AppendChild(Level4)

                        'Level4 = XmlDoc.CreateElement("tradeItemTaxAmount")

                        'Level5 = XmlDoc.CreateElement("taxPercentage")

                        'Level5.InnerText = "0.00"

                        'Level4.AppendChild(Level5)

                        'Level5 = XmlDoc.CreateElement("taxAmount")

                        'Level5.InnerText = "0.00"

                        'Level4.AppendChild(Level5)

                        'Level3.AppendChild(Level4)

                        'Level4 = XmlDoc.CreateElement("taxCategory")
                        'Level4.InnerText = "TRANSFERIDO"
                        'Level3.AppendChild(Level4)
                        ''attr = XmlDoc.CreateAttribute("type")
                        ''Level4.Attributes.Append(attr)
                        ''Level4.SetAttribute(attr.Name, "ON")

                        'Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("allowanceCharge")
                        attr = XmlDoc.CreateAttribute("allowanceChargeType")
                        Level3.Attributes.Append(attr)
                        Level3.SetAttribute(attr.Name, "ALLOWANCE_GLOBAL")

                        Level4 = XmlDoc.CreateElement("specialServicesType")
                        Level4.InnerText = "PAD"

                        Level3.AppendChild(Level4)

                        Level4 = XmlDoc.CreateElement("monetaryAmountOrPercentage")

                        Level5 = XmlDoc.CreateElement("percentagePerUnit")
                        Level5.InnerText = sboConsultaAddenda_02.Fields.Item("DiscPrcnt").Value.ToString.Trim

                        Level4.AppendChild(Level5)

                        Level5 = XmlDoc.CreateElement("ratePerUnit")

                        Level6 = XmlDoc.CreateElement("amountPerUnit")
                        Level6.InnerText = sboConsultaAddenda_02.Fields.Item("DifLine").Value.ToString.Trim

                        Level5.AppendChild(Level6)

                        Level4.AppendChild(Level5)

                        Level3.AppendChild(Level4)

                        Level2.AppendChild(Level3)

                        '---------------------------------------------------------------------------------

                        '---------------------------------------------------------------------------------

                        Level3 = XmlDoc.CreateElement("palletInformation")

                        Level4 = XmlDoc.CreateElement("description")
                        Level4.InnerText = ""

                        attr = XmlDoc.CreateAttribute("type")
                        Level4.Attributes.Append(attr)
                        Level4.SetAttribute(attr.Name, "")
                        Level3.AppendChild(Level4)

                        Level4 = XmlDoc.CreateElement("transport")

                        Level5 = XmlDoc.CreateElement("methodOfPayment")
                        Level5.InnerText = ""
                        'Level5.InnerText = sboConsultaAddenda_02.Fields.Item("LineTotal").Value.ToString.Trim

                        Level4.AppendChild(Level5)

                        Level3.AppendChild(Level4)

                        Level4 = XmlDoc.CreateElement("prepactCant")
                        Level4.InnerText = sboConsultaAddenda_02.Fields.Item("U_BXP_ADD_PCAN").Value.ToString.Trim
                        Level3.AppendChild(Level4)


                        '---------------------------------------------------------------------------------

                        Level2.AppendChild(Level3)


                        Level3 = XmlDoc.CreateElement("totalLineAmount")

                        Level4 = XmlDoc.CreateElement("grossAmount")

                        Level5 = XmlDoc.CreateElement("Amount")
                        Level5.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_02.Fields.Item("TotalAntesDescuento").Value.ToString.Trim, sError)
                        'Level5.InnerText = sboConsultaAddenda_02.Fields.Item("LineTotal").Value.ToString.Trim

                        Level4.AppendChild(Level5)

                        Level3.AppendChild(Level4)

                        Level4 = XmlDoc.CreateElement("netAmount")

                        Level5 = XmlDoc.CreateElement("Amount")
                        Level5.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_02.Fields.Item("TotalDespuesDescuento").Value.ToString.Trim, sError)
                        'Level5.InnerText = sboConsultaAddenda_02.Fields.Item("LineTotal").Value.ToString.Trim

                        Level4.AppendChild(Level5)

                        Level3.AppendChild(Level4)

                        Level2.AppendChild(Level3)

                        Level1.AppendChild(Level2)

                        sboConsultaAddenda_02.MoveNext()


                    Next

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 14 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level2 = XmlDoc.CreateElement("totalAmount")

                    Level3 = XmlDoc.CreateElement("Amount")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("BaseAmount").Value.ToString.Trim, sError)
                    'Level3.InnerText = sboConsultaAddenda_01.Fields.Item("BaseAmount").Value.ToString.Trim

                    Level2.AppendChild(Level3)
                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("TotalAllowanceCharge")

                    attr = XmlDoc.CreateAttribute("allowanceOrChargeType")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, "ALLOWANCE")

                    Level3 = XmlDoc.CreateElement("specialServicesType")
                    Level3.InnerText = "TD"
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("Amount")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("Descuento").Value.ToString.Trim, sError)
                    'Level3.InnerText = sboConsultaAddenda_01.Fields.Item("Descuento").Value.ToString.Trim

                    Level2.AppendChild(Level3)
                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("baseAmount")

                    Level3 = XmlDoc.CreateElement("Amount")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("BaseAmount").Value.ToString.Trim, sError)
                    'Level3.InnerText = sboConsultaAddenda_01.Fields.Item("BaseAmount").Value.ToString.Trim

                    Level2.AppendChild(Level3)
                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("tax")

                    attr = XmlDoc.CreateAttribute("type")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, "VAT")

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 15 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("taxPercentage")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("TaxRate").Value.ToString.Trim, sError)
                    'Level3.InnerText = sboConsultaAddenda_01.Fields.Item("TaxRate").Value.ToString.Trim

                    Level2.AppendChild(Level3)



                    Funciones.Genericas.MostrarMensaje("Addenda CMX 16 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("taxAmount")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("taxAmount").Value.ToString.Trim, sError)
                    'Level3.InnerText = sboConsultaAddenda_01.Fields.Item("taxAmount").Value.ToString.Trim

                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("taxCategory")
                    Level3.InnerText = "TRANSFERIDO"

                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    'Level2 = XmlDoc.CreateElement("tax")

                    'attr = XmlDoc.CreateAttribute("type")
                    'Level2.Attributes.Append(attr)
                    'Level2.SetAttribute(attr.Name, "GST")

                    'Funciones.Genericas.MostrarMensaje("Addenda CMX 15 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    'Level3 = XmlDoc.CreateElement("taxPercentage")
                    'Level3.InnerText = "0.00"
                    ''Level3.InnerText = sboConsultaAddenda_01.Fields.Item("TaxRate").Value.ToString.Trim

                    'Level2.AppendChild(Level3)



                    'Funciones.Genericas.MostrarMensaje("Addenda CMX 16 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    'Level3 = XmlDoc.CreateElement("taxAmount")
                    'Level3.InnerText = "0.00"
                    ''Level3.InnerText = sboConsultaAddenda_01.Fields.Item("taxAmount").Value.ToString.Trim

                    'Level2.AppendChild(Level3)

                    'Level3 = XmlDoc.CreateElement("taxCategory")
                    'Level3.InnerText = "TRANSFERIDO"

                    'Level2.AppendChild(Level3)

                    'Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("payableAmount")

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 17 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("Amount")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("DocTotal").Value.ToString.Trim, sError)
                    'Level3.InnerText = sboConsultaAddenda_01.Fields.Item("DocTotal").Value.ToString.Trim

                    Level2.AppendChild(Level3)
                    Level1.AppendChild(Level2)

                    Level0.AppendChild(Level1)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 18 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    XmlDoc.DocumentElement.AppendChild(Level0)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 18 - " + sDirectorioXML, Variables.Globales.FormasMensajes.BarraEstado)

                    XmlDoc.Save(sDirectorioXML)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 19 - ", Variables.Globales.FormasMensajes.BarraEstado)

                End If

                If Addenda = "S" Then

                    sDirectorioXML = sDirectorioXML.Replace("SAT", "Soriana")
                    sRuta = sRuta.Replace("SAT", "Soriana")

                    If Not Directory.Exists(sRuta) Then
                        Directory.CreateDirectory(sRuta)
                    End If

                    Dim XmlDoc As XmlDocument = New XmlDocument
                    Dim Level0 As XmlElement = Nothing
                    Dim Level1 As XmlElement = Nothing
                    Dim Level2 As XmlElement = Nothing
                    Dim Level3 As XmlElement = Nothing
                    Dim Level4 As XmlElement = Nothing
                    Dim Level5 As XmlElement = Nothing
                    Dim Level6 As XmlElement = Nothing

                    Dim attr As XmlAttribute = Nothing

                    If File.Exists(sDirectorioXML) Then
                        File.Delete(sDirectorioXML)
                    End If

                    Select Case Variables.Globales.DI_API.DbServerType
                        Case BoDataServerTypes.dst_HANADB
                            sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_S_01.sql")
                        Case Else
                            sQuery.Value = String.Empty   'Agregar consulta SQL
                    End Select

                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                    sboConsultaAddenda_01 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_01.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)
                    sboConsultaAddenda_01.MoveFirst()

                    'sboConsultaAddenda_01 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                    'sboConsultaAddenda_01.DoQuery(sQuery)

                    'sboConsultaAddenda_01.MoveFirst()

                    Select Case Variables.Globales.DI_API.DbServerType
                        Case BoDataServerTypes.dst_HANADB
                            sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_S_02.sql")
                        Case Else
                            sQuery.Value = String.Empty   'Agregar consulta SQL
                    End Select

                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                    sboConsultaAddenda_02 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_02.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)
                    sboConsultaAddenda_02.MoveFirst()

                    'sboConsultaAddenda_02 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                    'sboConsultaAddenda_02.DoQuery(sQuery)

                    'sboConsultaAddenda_02.MoveFirst()




                    Select Case Variables.Globales.DI_API.DbServerType
                        Case BoDataServerTypes.dst_HANADB
                            sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_S_03.sql")
                        Case Else
                            sQuery.Value = String.Empty   'Agregar consulta SQL
                    End Select

                    sQuery.Value = sQuery.Value.Replace("@1", iDocEntry.ToString)

                    sboConsultaAddenda_03 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_03.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)
                    sboConsultaAddenda_03.MoveFirst()

                    'sboConsultaAddenda_03 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                    'sboConsultaAddenda_03.DoQuery(sQuery)

                    'sboConsultaAddenda_03.MoveFirst()


                    Funciones.Genericas.MostrarMensaje("Generar Ruta Timbrado - " + sDirectorioXMLTemp, Variables.Globales.FormasMensajes.BarraEstado)
                    Funciones.Genericas.MostrarMensaje("Generar Ruta Addenda - " + sDirectorioXML, Variables.Globales.FormasMensajes.BarraEstado)

                    XmlDoc.Load(sDirectorioXMLTemp)

                    Level0 = XmlDoc.CreateElement("cfdi:Addenda", "http://www.sat.gob.mx/cfd/4")
                    Level0 = XmlDoc.CreateElement("cfdi", "Addenda", "http://www.sat.gob.mx/cfd/4")

                    Level1 = XmlDoc.CreateElement("DSCargaRemisionProv")

                    Level2 = XmlDoc.CreateElement("Remision")
                    attr = XmlDoc.CreateAttribute("RowOrder")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, sboConsultaAddenda_01.Fields.Item("RowOrder").Value.ToString.Trim)

                    attr = XmlDoc.CreateAttribute("Id")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, sboConsultaAddenda_01.Fields.Item("RemisionId").Value.ToString.Trim)

                    Level3 = XmlDoc.CreateElement("Proveedor")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("Proveedor").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    'If sRemision.Trim.Length = 0 Then
                    '    attrdoc = XmlDoc.GetElementsByTagName("Comprobante", sCNST_UrlSAT)(0).Attributes("Serie")
                    '    sRemision = invMeths.getValorAtributo(attrdoc, "")
                    '    attrdoc = XmlDoc.GetElementsByTagName("Comprobante", sCNST_UrlSAT)(0).Attributes("Folio")
                    '    sRemision += invMeths.getValorAtributo(attrdoc, "")
                    'End If

                    Level3 = XmlDoc.CreateElement("Remision")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("RemisionNo").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("Consecutivo")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("Consecutivo").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("FechaRemision")
                    'Level3.InnerText = "2023-08-04T00:00:00"

                    Dim Mes_ADD_S As String = CDate(sboConsultaAddenda_01.Fields.Item("FechaRemision").Value.ToString.Trim).Month.ToString

                    If Mes_ADD_S.Length = 1 Then
                        Mes_ADD_S = "0" + Mes_ADD_S
                    End If

                    Dim Dia_ADD_S As String = CDate(sboConsultaAddenda_01.Fields.Item("FechaRemision").Value.ToString.Trim).Day.ToString

                    If Dia_ADD_S.Length = 1 Then
                        Dia_ADD_S = "0" + Dia_ADD_S
                    End If

                    Level3.InnerText = CDate(sboConsultaAddenda_01.Fields.Item("FechaRemision").Value.ToString.Trim).Year.ToString + "-" + Mes_ADD_S + "-" + Dia_ADD_S + "T00:00:00"
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("Tienda")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("Tienda").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("TipoMoneda")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("TipoMoneda").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("TipoBulto")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("TipoBulto").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("EntregaMercancia")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("EntregaMercancia").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("CumpleReqFiscales")
                    Level3.InnerText = "true"
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("CantidadBultos")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("CantidadBultos").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("Subtotal")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("SubTotal").Value.ToString.Trim, sError)
                    Level2.AppendChild(Level3)


                    Level3 = XmlDoc.CreateElement("Descuentos")
                    Level3.InnerText = "0.00"
                    Level2.AppendChild(Level3)

                    'Dim sError As String

                    Level3 = XmlDoc.CreateElement("IEPS")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_03.Fields.Item("IEPS").Value.ToString.Trim, sError)
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("IVA")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_03.Fields.Item("IVA").Value.ToString.Trim, sError)
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("OtrosImpuestos")
                    Level3.InnerText = "0"
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("Total")
                    'Level3.InnerText = sTotal
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("Total").Value.ToString.Trim, sError)
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("CantidadPedidos")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("CantidadPedidos").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    If String.IsNullOrEmpty(sboConsultaAddenda_01.Fields.Item("FolioNotaEntrada").Value.ToString.Trim) Then
                        Dim Mes_ADD_S2 As String = CDate(sboConsultaAddenda_01.Fields.Item("FechaEntregaMercancia").Value.ToString.Trim).Month.ToString

                        If Mes_ADD_S2.Length = 1 Then
                            Mes_ADD_S2 = "0" + Mes_ADD_S2
                        End If

                        Dim Dia_ADD_S2 As String = CDate(sboConsultaAddenda_01.Fields.Item("FechaEntregaMercancia").Value.ToString.Trim).Day.ToString

                        If Dia_ADD_S2.Length = 1 Then
                            Dia_ADD_S2 = "0" + Dia_ADD_S2
                        End If


                        Level3 = XmlDoc.CreateElement("FechaEntregaMercancia")
                        Level3.InnerText = CDate(sboConsultaAddenda_01.Fields.Item("FechaEntregaMercancia").Value.ToString.Trim).Year.ToString + "-" + Mes_ADD_S2 + "-" + Dia_ADD_S2
                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("Cita")
                        Level3.InnerText = sboConsultaAddenda_01.Fields.Item("Cita").Value.ToString.Trim
                        Level2.AppendChild(Level3)
                    Else
                        Level3 = XmlDoc.CreateElement("FolioNotaEntrada")
                        Level3.InnerText = sboConsultaAddenda_01.Fields.Item("FolioNotaEntrada").Value.ToString.Trim
                        Level2.AppendChild(Level3)
                    End If



                    'If sCita13.Trim.Length > 0 Then
                    '    Level3 = XmlDoc.CreateElement("Cita")
                    '    Level3.InnerText = sCita13
                    '    Level2.AppendChild(Level3)
                    'End If

                    'If sFolioNotaEntrada14.Trim.Length > 0 Then
                    '    Level3 = XmlDoc.CreateElement("FolioNotaEntrada")
                    '    Level3.InnerText = sFolioNotaEntrada14
                    '    Level2.AppendChild(Level3)
                    'End If

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("Pedidos")
                    attr = XmlDoc.CreateAttribute("RowOrder")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, "1")

                    attr = XmlDoc.CreateAttribute("Id")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, "Pedidos1")

                    Level3 = XmlDoc.CreateElement("Proveedor")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("Proveedor").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("Remision")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("RemisionNo").Value.ToString.Trim
                    Level2.AppendChild(Level3)


                    Level3 = XmlDoc.CreateElement("FolioPedido")
                    'If sFolioPedido18.Trim.Length > 0 Then Level3.InnerText = sFolioPedido18
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("FolioPedido").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("Tienda")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("Tienda").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    'If sCantidadArticulos = "0" Then
                    '    sCantidadArticulos = XmlDoc.GetElementsByTagName("Concepto", sCNST_UrlSAT).Count.ToString
                    '    GenMeths.FillLog(sCNST_AddendaID, sLogFilePath, "entre a cero --  ")
                    '    GenMeths.FillLog(sCNST_AddendaID, sLogFilePath, XmlDoc.GetElementsByTagName("Concepto", sCNST_UrlSAT).Count.ToString)
                    '    GenMeths.FillLog(sCNST_AddendaID, sLogFilePath, "entre a cero --  ")
                    'ElseIf sCantidadArticulos = "BULTOS" Then
                    '    sCantidadArticulos = iCantBultos.ToString
                    '    GenMeths.FillLog(sCNST_AddendaID, sLogFilePath, "entre a BULTOS --  ")
                    'End If

                    Level3 = XmlDoc.CreateElement("CantidadArticulos")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("CantidadArticulos").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    ' v 1.0.0.13
                    'Level3 = XmlDoc.CreateElement("PedidoEmitidoProveedor")
                    'Level3.InnerText = "SI"
                    'Level2.AppendChild(Level3)


                    Level1.AppendChild(Level2)

                    Dim RowOrder As Integer = 0

                    sboConsultaAddenda_02.MoveFirst()

                    For iIndiceAddenda = 0 To sboConsultaAddenda_02.RecordCount - 1


                        RowOrder = RowOrder + 1

                        Level2 = XmlDoc.CreateElement("Articulos")
                        attr = XmlDoc.CreateAttribute("RowOrder")
                        Level2.Attributes.Append(attr)
                        Level2.SetAttribute(attr.Name, RowOrder.ToString)

                        attr = XmlDoc.CreateAttribute("Id")
                        Level2.Attributes.Append(attr)
                        Level2.SetAttribute(attr.Name, sboConsultaAddenda_02.Fields.Item("Id").Value.ToString.Trim)

                        Level3 = XmlDoc.CreateElement("Proveedor")
                        'If sProveedor17.Trim.Length > 0 Then Level3.InnerText = sProveedor17
                        Level3.InnerText = sboConsultaAddenda_01.Fields.Item("Proveedor").Value.ToString.Trim
                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("Remision")
                        Level3.InnerText = sboConsultaAddenda_01.Fields.Item("RemisionNo").Value.ToString.Trim
                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("FolioPedido")
                        'If sFolioPedido18.Trim.Length > 0 Then Level3.InnerText = sFolioPedido18
                        Level3.InnerText = sboConsultaAddenda_01.Fields.Item("FolioPedido").Value.ToString.Trim
                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("Tienda")
                        Level3.InnerText = sboConsultaAddenda_01.Fields.Item("Tienda").Value.ToString.Trim
                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("Codigo")
                        Level3.InnerText = sboConsultaAddenda_02.Fields.Item("Codigo").Value.ToString.Trim
                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("CantidadUnidadCompra")
                        Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_02.Fields.Item("CantidadUnidadCompra").Value.ToString.Trim, sError)
                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("CostoNetoUnidadCompra")
                        Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_02.Fields.Item("CostoNetoUnidadCompra").Value.ToString.Trim, sError)
                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("PorcentajeIEPS")
                        Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_02.Fields.Item("PorcentajeIEPS").Value.ToString.Trim, sError)
                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("PorcentajeIVA")
                        Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_02.Fields.Item("PorcentajeIVA").Value.ToString.Trim, sError)
                        Level2.AppendChild(Level3)

                        Level1.AppendChild(Level2)

                        sboConsultaAddenda_02.MoveNext()

                    Next



                    Level0.AppendChild(Level1)

                    XmlDoc.DocumentElement.AppendChild(Level0)

                    XmlDoc.Save(sDirectorioXML)

                End If

                If Addenda = "INS" Then
                    sDirectorioXML = sDirectorioXML.Replace("SAT", "INSABI")
                    sRuta = sRuta.Replace("SAT", "INSABI")

                    If Not Directory.Exists(sRuta) Then
                        Directory.CreateDirectory(sRuta)
                    End If

                    Dim XmlDoc As XmlDocument = New XmlDocument
                    Dim Level0 As XmlElement = Nothing
                    Dim Level1 As XmlElement = Nothing
                    Dim Level2 As XmlElement = Nothing
                    Dim Level3 As XmlElement = Nothing
                    Dim Level4 As XmlElement = Nothing
                    Dim Level5 As XmlElement = Nothing
                    Dim Level6 As XmlElement = Nothing

                    Dim attr As XmlAttribute = Nothing

                    If File.Exists(sDirectorioXML) Then
                        File.Delete(sDirectorioXML)
                    End If

                    Select Case Variables.Globales.DI_API.DbServerType
                        Case BoDataServerTypes.dst_HANADB
                            sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_INSABI_01.sql")
                        Case Else
                            sQuery.Value = String.Empty   'Agregar consulta SQL
                    End Select

                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                    sboConsultaAddenda_01 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_01.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)
                    sboConsultaAddenda_01.MoveFirst()


                    XmlDoc.Load(sDirectorioXMLTemp)

                    Level0 = XmlDoc.CreateElement("cfdi:Addenda", "http://www.sat.gob.mx/cfd/4")
                    Level0 = XmlDoc.CreateElement("cfdi", "Addenda", "http://www.sat.gob.mx/cfd/4")

                    Level1 = XmlDoc.CreateElement("REM")

                    Level2 = XmlDoc.CreateElement("NOS")
                    Level2.InnerText = sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDNS").Value.ToString.Trim

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("OR")
                    Level2.InnerText = sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDNR").Value.ToString.Trim

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("CLUES")
                    Level2.InnerText = sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDCL").Value.ToString.Trim

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("CONTRATO")
                    Level2.InnerText = sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDCT").Value.ToString.Trim

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("FEEX")
                    Level2.InnerText = sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDFR").Value.ToString.Trim

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("FEEN")
                    Level2.InnerText = sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDFE").Value.ToString.Trim

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("FERE")
                    Level2.InnerText = sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDFS").Value.ToString.Trim

                    Level1.AppendChild(Level2)

                    Level0.AppendChild(Level1)

                    XmlDoc.DocumentElement.AppendChild(Level0)

                    XmlDoc.Save(sDirectorioXML)
                End If

                If Addenda = "KYM" Then
                    Dim XmlDoc As XmlDocument = New XmlDocument
                    Dim Level0 As XmlElement = Nothing
                    Dim Level1 As XmlElement = Nothing
                    Dim Level2 As XmlElement = Nothing
                    Dim Level3 As XmlElement = Nothing
                    Dim Level4 As XmlElement = Nothing
                    Dim Level5 As XmlElement = Nothing
                    Dim Level6 As XmlElement = Nothing

                    Dim attr As XmlAttribute = Nothing

                    If File.Exists(sDirectorioXML) Then
                        File.Delete(sDirectorioXML)
                    End If

                    Funciones.Genericas.MostrarMensaje("Generar Ruta Timbrado - " + sDirectorioXMLTemp, Variables.Globales.FormasMensajes.BarraEstado)
                    Funciones.Genericas.MostrarMensaje("Generar Ruta Addenda - " + sDirectorioXML, Variables.Globales.FormasMensajes.BarraEstado)

                    XmlDoc.Load(sDirectorioXMLTemp)

                    sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_Addenda_Kim_01.sql")

                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                    sboConsultaAddenda_01 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                    sboConsultaAddenda_01.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    sboConsultaAddenda_01.MoveFirst()


                    sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_Addenda_Kim_02.sql")

                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)


                    sboConsultaAddenda_02 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_02.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    sboConsultaAddenda_02.MoveFirst()


                    Level0 = XmlDoc.CreateElement("cfdi:Addenda", "http://www.sat.gob.mx/cfd/4")
                    Level0 = XmlDoc.CreateElement("cfdi", "Addenda", "http://www.sat.gob.mx/cfd/4")
                    Level1 = XmlDoc.CreateElement("requestForPayment")

                    Dim mes As String = CStr(CDate(sboConsultaAddenda_01.Fields.Item("DocDate").Value.ToString.Trim).Month)
                    Dim dia As String = CStr(CDate(sboConsultaAddenda_01.Fields.Item("DocDate").Value.ToString.Trim).Day)

                    If mes.Length = 1 Then
                        mes = "0" + mes
                    End If

                    If dia.Length = 1 Then
                        dia = "0" + dia
                    End If

                    attr = XmlDoc.CreateAttribute("DeliveryDate")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, CStr(CDate(sboConsultaAddenda_01.Fields.Item("DocDate").Value.ToString.Trim).Year) + "-" + mes + "-" + dia)

                    attr = XmlDoc.CreateAttribute("documentStatus")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, "ORIGINAL")

                    attr = XmlDoc.CreateAttribute("documentStructureVersion")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, "AMC7.1")

                    attr = XmlDoc.CreateAttribute("contentVersion")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, "1.3.1")

                    attr = XmlDoc.CreateAttribute("type")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, "SimpleInvoiceType")

                    Level2 = XmlDoc.CreateElement("requestForPaymentIdentification")

                    Level3 = XmlDoc.CreateElement("entityType")
                    Level3.InnerText = "INVOICE"
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("uniqueCreatorIdentification")
                    Level3.InnerText = CStr(sboConsultaAddenda_01.Fields.Item("SeriesName").Value.ToString.Trim) + CStr(sboConsultaAddenda_01.Fields.Item("DocNum").Value.ToString.Trim)
                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("specialInstruction")

                    attr = XmlDoc.CreateAttribute("code")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, "AAB")

                    Level3 = XmlDoc.CreateElement("text")
                    Level3.InnerText = "DNET"
                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("AdditionalInformation")

                    Level3 = XmlDoc.CreateElement("referenceIdentification")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("NumAtCard").Value.ToString.Trim

                    attr = XmlDoc.CreateAttribute("type")
                    Level3.Attributes.Append(attr)
                    Level3.SetAttribute(attr.Name, "ATZ")

                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("seller")

                    Level3 = XmlDoc.CreateElement("alternatePartyIdentification")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("GlblLocNum").Value.ToString.Trim

                    attr = XmlDoc.CreateAttribute("type")
                    Level3.Attributes.Append(attr)
                    Level3.SetAttribute(attr.Name, "SELLER_ASSIGNED_IDENTIFIER_FOR_A_PARTY")

                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("paymentTerms")

                    Level3 = XmlDoc.CreateElement("netPayment")

                    attr = XmlDoc.CreateAttribute("netPaymentTermsType")
                    Level3.Attributes.Append(attr)
                    Level3.SetAttribute(attr.Name, "BASIC_NET")

                    Level4 = XmlDoc.CreateElement("paymentTimePeriod")

                    Level5 = XmlDoc.CreateElement("timePeriodDue")

                    attr = XmlDoc.CreateAttribute("timePeriod")
                    Level5.Attributes.Append(attr)
                    Level5.SetAttribute(attr.Name, "DAYS")

                    Level6 = XmlDoc.CreateElement("value")
                    Level6.InnerText = sboConsultaAddenda_01.Fields.Item("ExtraDays").Value.ToString.Trim

                    Level5.AppendChild(Level6)

                    Level4.AppendChild(Level5)

                    Level3.AppendChild(Level4)

                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("shipmentDetail")
                    Level2.InnerText = "36201"

                    Level1.AppendChild(Level2)

                    For iIndiceAddenda = 0 To sboConsultaAddenda_02.RecordCount - 1
                        Level2 = XmlDoc.CreateElement("lineItem")
                        Level2.InnerText = ""

                        attr = XmlDoc.CreateAttribute("type")
                        Level2.Attributes.Append(attr)
                        Level2.SetAttribute(attr.Name, "SimpleInvoiceLineItemType")

                        attr = XmlDoc.CreateAttribute("number")
                        Level2.Attributes.Append(attr)
                        Level2.SetAttribute(attr.Name, sboConsultaAddenda_02.Fields.Item("VisOrder").Value.ToString.Trim)

                        Level3 = XmlDoc.CreateElement("tradeItemIdentification")

                        Level4 = XmlDoc.CreateElement("gtin")
                        Level4.InnerText = sboConsultaAddenda_02.Fields.Item("gtin").Value.ToString.Trim

                        Level3.AppendChild(Level4)

                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("alternateTradeItemIdentification")

                        attr = XmlDoc.CreateAttribute("type")
                        Level3.Attributes.Append(attr)
                        Level3.SetAttribute(attr.Name, "BUYER_ASSIGNED")

                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("tradeItemDescriptionInformation")

                        Level4 = XmlDoc.CreateElement("longText")
                        Level4.InnerText = sboConsultaAddenda_02.Fields.Item("Dscription").Value.ToString.Trim
                        Level3.AppendChild(Level4)

                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("invoicedQuantity")

                        attr = XmlDoc.CreateAttribute("unitOfMeasure")
                        Level3.Attributes.Append(attr)
                        Level3.SetAttribute(attr.Name, "KGS")

                        Level3.InnerText = sboConsultaAddenda_02.Fields.Item("invoicedQuantity").Value.ToString.Trim

                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("grossPrice")

                        Level4 = XmlDoc.CreateElement("Amount")
                        Level4.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_02.Fields.Item("grossPrice").Value.ToString.Trim, sError)
                        'Level4.InnerText = sboConsultaAddenda_02.Fields.Item("grossPrice").Value.ToString.Trim

                        Level3.AppendChild(Level4)

                        Level2.AppendChild(Level3)

                        'Level3 = XmlDoc.CreateElement("AdditionalInformation")

                        'Level4 = XmlDoc.CreateElement("referenceIdentification")

                        'attr = XmlDoc.CreateAttribute("type")
                        'Level4.Attributes.Append(attr)
                        'Level4.SetAttribute(attr.Name, "ON")

                        'Level3.AppendChild(Level4)

                        'Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("totalLineAmount")

                        Level4 = XmlDoc.CreateElement("grossAmount")

                        Level5 = XmlDoc.CreateElement("Amount")
                        Level5.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_02.Fields.Item("LineTotal").Value.ToString.Trim, sError)
                        'Level5.InnerText = sboConsultaAddenda_02.Fields.Item("LineTotal").Value.ToString.Trim

                        Level4.AppendChild(Level5)

                        Level3.AppendChild(Level4)

                        Level2.AppendChild(Level3)

                        Level1.AppendChild(Level2)

                    Next

                    Level2 = XmlDoc.CreateElement("baseAmount")

                    Level3 = XmlDoc.CreateElement("Amount")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("BaseAmount").Value.ToString.Trim, sError)
                    'Level3.InnerText = sboConsultaAddenda_01.Fields.Item("BaseAmount").Value.ToString.Trim

                    Level2.AppendChild(Level3)
                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("tax")

                    attr = XmlDoc.CreateAttribute("type")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, "VAT")

                    Level3 = XmlDoc.CreateElement("taxPercentage")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("TaxRate").Value.ToString.Trim, sError)
                    'Level3.InnerText = sboConsultaAddenda_01.Fields.Item("TaxRate").Value.ToString.Trim

                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("taxAmount")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("taxAmount").Value.ToString.Trim, sError)
                    'Level3.InnerText = sboConsultaAddenda_01.Fields.Item("taxAmount").Value.ToString.Trim

                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("taxCategory")
                    Level3.InnerText = "TRANSFERIDO"

                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("payableAmount")

                    Level3 = XmlDoc.CreateElement("Amount")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("DocTotal").Value.ToString.Trim, sError)
                    'Level3.InnerText = sboConsultaAddenda_01.Fields.Item("DocTotal").Value.ToString.Trim

                    Level2.AppendChild(Level3)
                    Level1.AppendChild(Level2)

                    Level0.AppendChild(Level1)

                    XmlDoc.DocumentElement.AppendChild(Level0)

                    XmlDoc.Save(sDirectorioXML)

                End If

                If Addenda = "NES" Then
                    Dim XmlDoc As XmlDocument = New XmlDocument
                    Dim Level0 As XmlElement = Nothing
                    Dim Level1 As XmlElement = Nothing
                    Dim Level2 As XmlElement = Nothing
                    Dim Level3 As XmlElement = Nothing

                    If File.Exists(sDirectorioXML) Then
                        File.Delete(sDirectorioXML)
                    End If

                    Funciones.Genericas.MostrarMensaje("Generar Ruta Timbrado - " + sDirectorioXMLTemp, Variables.Globales.FormasMensajes.BarraEstado)
                    Funciones.Genericas.MostrarMensaje("Generar Ruta Addenda - " + sDirectorioXML, Variables.Globales.FormasMensajes.BarraEstado)

                    XmlDoc.Load(sDirectorioXMLTemp)


                    sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_Addenda_Nes_01.sql")

                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                    sboConsultaAddenda_01 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                    sboConsultaAddenda_01.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    sboConsultaAddenda_01.MoveFirst()

                    sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_Addenda_Nes_02.sql")

                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)


                    sboConsultaAddenda_02 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_02.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    sboConsultaAddenda_02.MoveFirst()


                    Level0 = XmlDoc.CreateElement("cfdi", "Addenda", "http://www.sat.gob.mx/cfd/4")

                    Level1 = XmlDoc.CreateElement("general")
                    Level2 = XmlDoc.CreateElement("FacturaOriginal")
                    Level1.AppendChild(Level2)
                    Level2 = XmlDoc.CreateElement("FechaEntrega")
                    Level1.AppendChild(Level2)
                    Level2 = XmlDoc.CreateElement("FechaEnvio")
                    Level1.AppendChild(Level2)
                    Level2 = XmlDoc.CreateElement("FechaVencimiento")
                    Level1.AppendChild(Level2)
                    Level2 = XmlDoc.CreateElement("OrdenCompra")
                    Level2.InnerText = sboConsultaAddenda_01.Fields.Item("NumAtCard").Value.ToString.Trim
                    Level1.AppendChild(Level2)
                    Level2 = XmlDoc.CreateElement("NumClienteOB10")
                    Level2.InnerText = sboConsultaAddenda_01.Fields.Item("GlblLocNum").Value.ToString.Trim
                    Level1.AppendChild(Level2)
                    Level2 = XmlDoc.CreateElement("EnviarNombre")
                    Level2.InnerText = sboConsultaAddenda_01.Fields.Item("StreetS").Value.ToString.Trim
                    Level1.AppendChild(Level2)
                    Level2 = XmlDoc.CreateElement("EnviarDireccion1")
                    Level2.InnerText = sboConsultaAddenda_01.Fields.Item("BlockS").Value.ToString.Trim
                    Level1.AppendChild(Level2)
                    Level2 = XmlDoc.CreateElement("EnviarDireccion2")
                    Level2.InnerText = sboConsultaAddenda_01.Fields.Item("CountyS").Value.ToString.Trim
                    Level1.AppendChild(Level2)
                    Level2 = XmlDoc.CreateElement("EnviarCiudad")
                    Level2.InnerText = sboConsultaAddenda_01.Fields.Item("CityS").Value.ToString.Trim
                    Level1.AppendChild(Level2)
                    Level2 = XmlDoc.CreateElement("EnviarEstado")
                    Level2.InnerText = sboConsultaAddenda_01.Fields.Item("StateS").Value.ToString.Trim
                    Level1.AppendChild(Level2)
                    Level2 = XmlDoc.CreateElement("EnviarCP")
                    Level2.InnerText = sboConsultaAddenda_01.Fields.Item("ZipCodeS").Value.ToString.Trim
                    Level1.AppendChild(Level2)
                    Level0.AppendChild(Level1)

                    Level1 = XmlDoc.CreateElement("DetalleLineaFactura")
                    Level2 = XmlDoc.CreateElement("Detalle")
                    Level1.AppendChild(Level2)

                    Level3 = XmlDoc.CreateElement("OrdenCompraLinea")
                    Level3.InnerText = sboConsultaAddenda_02.Fields.Item("VisOrder").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("OrdenCompra")
                    Level3.InnerText = sboConsultaAddenda_02.Fields.Item("U_BXP_OC").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("CodigoProducto")
                    Level3.InnerText = sboConsultaAddenda_02.Fields.Item("ItemCode").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("DescripcionProducto")
                    Level3.InnerText = sboConsultaAddenda_02.Fields.Item("Dscription").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("PrecioUnitario")
                    'Level3.InnerText = sboConsultaAddenda_02.Fields.Item("Price").Value.ToString.Trim
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_02.Fields.Item("Price").Value.ToString.Trim, sError)
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("Cantidad")
                    'Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_02.Fields.Item("Quantity").Value.ToString.Trim, True, FormatoXML.TiposCampo.Numerico)
                    'Level3.InnerText = sboConsultaAddenda_02.Fields.Item("Quantity").Value.ToString.Trim
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_02.Fields.Item("Quantity").Value.ToString.Trim, sError)
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("NumeroGR")
                    Level3.InnerText = sboConsultaAddenda_02.Fields.Item("U_BXP_ARTAD").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("LineaImpuesto")
                    Level3.InnerText = ""
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("MontoTotal")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_02.Fields.Item("LineTotal").Value.ToString.Trim, sError)
                    'Level3.InnerText = sboConsultaAddenda_02.Fields.Item("LineTotal").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("RailTruck")
                    Level3.InnerText = ""
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("Comentarios")
                    Level3.InnerText = ""
                    Level2.AppendChild(Level3)

                    Level0.AppendChild(Level1)

                    XmlDoc.DocumentElement.AppendChild(Level0)

                    XmlDoc.Save(sDirectorioXML)

                End If

                If Addenda = "IMB" Then
                    Dim XmlDoc As XmlDocument = New XmlDocument
                    Dim Level0 As XmlElement = Nothing
                    Dim Level1 As XmlElement = Nothing
                    Dim Level2 As XmlElement = Nothing
                    Dim Level3 As XmlElement = Nothing

                    If File.Exists(sDirectorioXML) Then
                        File.Delete(sDirectorioXML)
                    End If

                    Funciones.Genericas.MostrarMensaje("Generar Ruta Timbrado - " + sDirectorioXMLTemp, Variables.Globales.FormasMensajes.BarraEstado)
                    Funciones.Genericas.MostrarMensaje("Generar Ruta Addenda - " + sDirectorioXML, Variables.Globales.FormasMensajes.BarraEstado)

                    XmlDoc.Load(sDirectorioXMLTemp)


                    sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_IMB_01.sql")

                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                    sboConsultaAddenda_01 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                    sboConsultaAddenda_01.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    sboConsultaAddenda_01.MoveFirst()




                    Level0 = XmlDoc.CreateElement("cfdi", "Addenda", "http://www.sat.gob.mx/cfd/4")

                    Level1 = XmlDoc.CreateElement("Documento")
                    Level2 = XmlDoc.CreateElement("FacturaFemsa")

                    Level3 = XmlDoc.CreateElement("noVersAdd")
                    Level3.InnerText = "1"
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("claseDoc")
                    Level3.InnerText = "1"
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("noSociedad")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDTS").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("noProveedor")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDIP").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("noPedido")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDPR").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("moneda")
                    Level3.InnerText = "MXN"
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("noEntrada")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDEN").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("noRemision")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDNR").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("noSocio")
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("centro")
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("iniPerLiq")
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("finPerLiq")
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("retencion1")
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("retencion2")
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("email")
                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    Level0.AppendChild(Level1)

                    XmlDoc.DocumentElement.AppendChild(Level0)

                    XmlDoc.Save(sDirectorioXML)

                End If


                If Addenda = "MAL" Then
                    Dim XmlDoc As XmlDocument = New XmlDocument
                    Dim Level0 As XmlElement = Nothing
                    Dim Level1 As XmlElement = Nothing
                    Dim Level2 As XmlElement = Nothing
                    Dim Level3 As XmlElement = Nothing

                    If File.Exists(sDirectorioXML) Then
                        File.Delete(sDirectorioXML)
                    End If

                    Funciones.Genericas.MostrarMensaje("Generar Ruta Timbrado - " + sDirectorioXMLTemp, Variables.Globales.FormasMensajes.BarraEstado)
                    Funciones.Genericas.MostrarMensaje("Generar Ruta Addenda - " + sDirectorioXML, Variables.Globales.FormasMensajes.BarraEstado)

                    XmlDoc.Load(sDirectorioXMLTemp)


                    sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_IMB_01.sql")

                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                    sboConsultaAddenda_01 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                    sboConsultaAddenda_01.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    sboConsultaAddenda_01.MoveFirst()




                    Level0 = XmlDoc.CreateElement("cfdi", "Addenda", "http://www.sat.gob.mx/cfd/4")

                    Level1 = XmlDoc.CreateElement("Documento")
                    Level2 = XmlDoc.CreateElement("FacturaFemsa")

                    Level3 = XmlDoc.CreateElement("noVersAdd")
                    Level3.InnerText = "1"
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("claseDoc")
                    Level3.InnerText = "1"
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("noSociedad")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDTS").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("noProveedor")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDIP").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("noPedido")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDPR").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("moneda")
                    Level3.InnerText = "MXN"
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("noEntrada")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDEN").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("noRemision")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDNR").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("noSocio")
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("centro")
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("iniPerLiq")
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("finPerLiq")
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("retencion1")
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("retencion2")
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("email")
                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    Level0.AppendChild(Level1)

                    XmlDoc.DocumentElement.AppendChild(Level0)

                    XmlDoc.Save(sDirectorioXML)

                End If

                If Addenda = "PTM" Then
                    Dim XmlDoc As XmlDocument = New XmlDocument
                    Dim Level0 As XmlElement = Nothing
                    Dim Level1 As XmlElement = Nothing
                    Dim Level2 As XmlElement = Nothing
                    Dim Level3 As XmlElement = Nothing

                    If File.Exists(sDirectorioXML) Then
                        File.Delete(sDirectorioXML)
                    End If

                    Funciones.Genericas.MostrarMensaje("Generar Ruta Timbrado - " + sDirectorioXMLTemp, Variables.Globales.FormasMensajes.BarraEstado)
                    Funciones.Genericas.MostrarMensaje("Generar Ruta Addenda - " + sDirectorioXML, Variables.Globales.FormasMensajes.BarraEstado)

                    XmlDoc.Load(sDirectorioXMLTemp)


                    sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_IMB_01.sql")

                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                    sboConsultaAddenda_01 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                    sboConsultaAddenda_01.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    sboConsultaAddenda_01.MoveFirst()




                    Level0 = XmlDoc.CreateElement("cfdi", "Addenda", "http://www.sat.gob.mx/cfd/4")

                    Level1 = XmlDoc.CreateElement("Documento")
                    Level2 = XmlDoc.CreateElement("FacturaFemsa")

                    Level3 = XmlDoc.CreateElement("noVersAdd")
                    Level3.InnerText = "1"
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("claseDoc")
                    Level3.InnerText = "1"
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("noSociedad")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDTS").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("noProveedor")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDIP").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("noPedido")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDPR").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("moneda")
                    Level3.InnerText = "MXN"
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("noEntrada")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDEN").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("noRemision")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDNR").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("noSocio")
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("centro")
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("iniPerLiq")
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("finPerLiq")
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("retencion1")
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("retencion2")
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("email")
                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    Level0.AppendChild(Level1)

                    XmlDoc.DocumentElement.AppendChild(Level0)

                    XmlDoc.Save(sDirectorioXML)

                End If

                If Addenda = "PSK" Then
                    Dim XmlDoc As XmlDocument = New XmlDocument
                    Dim Level0 As XmlElement = Nothing
                    Dim Level1 As XmlElement = Nothing
                    Dim Level2 As XmlElement = Nothing
                    Dim Level3 As XmlElement = Nothing

                    If File.Exists(sDirectorioXML) Then
                        File.Delete(sDirectorioXML)
                    End If

                    Funciones.Genericas.MostrarMensaje("Generar Ruta Timbrado - " + sDirectorioXMLTemp, Variables.Globales.FormasMensajes.BarraEstado)
                    Funciones.Genericas.MostrarMensaje("Generar Ruta Addenda - " + sDirectorioXML, Variables.Globales.FormasMensajes.BarraEstado)

                    XmlDoc.Load(sDirectorioXMLTemp)


                    sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_IMB_01.sql")

                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                    sboConsultaAddenda_01 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                    sboConsultaAddenda_01.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    sboConsultaAddenda_01.MoveFirst()




                    Level0 = XmlDoc.CreateElement("cfdi", "Addenda", "http://www.sat.gob.mx/cfd/4")

                    Level1 = XmlDoc.CreateElement("plastek")

                    Level2 = XmlDoc.CreateElement("ordenCompra")
                    Level2.InnerText = sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDPR").Value.ToString.Trim
                    Level1.AppendChild(Level2)

                    Level0.AppendChild(Level1)

                    XmlDoc.DocumentElement.AppendChild(Level0)

                    XmlDoc.Save(sDirectorioXML)

                End If

                If Addenda = "YFA" Then
                    Dim XmlDoc As XmlDocument = New XmlDocument
                    Dim Level0 As XmlElement = Nothing
                    Dim Level1 As XmlElement = Nothing
                    Dim Level2 As XmlElement = Nothing
                    Dim Level3 As XmlElement = Nothing

                    Dim attr As XmlAttribute = Nothing

                    If File.Exists(sDirectorioXML) Then
                        File.Delete(sDirectorioXML)
                    End If

                    Funciones.Genericas.MostrarMensaje("Generar Ruta Timbrado - " + sDirectorioXMLTemp, Variables.Globales.FormasMensajes.BarraEstado)
                    Funciones.Genericas.MostrarMensaje("Generar Ruta Addenda - " + sDirectorioXML, Variables.Globales.FormasMensajes.BarraEstado)

                    XmlDoc.Load(sDirectorioXMLTemp)


                    sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_IMB_01.sql")

                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                    sboConsultaAddenda_01 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                    sboConsultaAddenda_01.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    sboConsultaAddenda_01.MoveFirst()




                    Level0 = XmlDoc.CreateElement("cfdi", "Addenda", "http://www.sat.gob.mx/cfd/4")

                    Level1 = XmlDoc.CreateElement("YFAI", "AddendaYFAI", "https://www.yfai.com/suppliers")

                    Level2 = XmlDoc.CreateElement("YFAI", "Factura", "https://www.yfai.com/suppliers")

                    attr = XmlDoc.CreateAttribute("Plant")
                    Level2.Attributes.Append(attr)
                    'Level2.SetAttribute(attr.Name, sboConsultaAddenda_01.Fields.Item("VisOrder").Value.ToString.Trim)
                    Level2.SetAttribute(attr.Name, sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDTS").Value.ToString.Trim)

                    attr = XmlDoc.CreateAttribute("FiscalDoc")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, sboConsultaAddenda_01.Fields.Item("DocNum").Value.ToString.Trim)

                    attr = XmlDoc.CreateAttribute("CompanyCode")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDER").Value.ToString.Trim)

                    attr = XmlDoc.CreateAttribute("CompanyName")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, sboConsultaAddenda_01.Fields.Item("U_BXP_INM_NMB_GEN").Value.ToString.Trim)

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("YFAI", "Moneda", "https://www.yfai.com/suppliers")

                    attr = XmlDoc.CreateAttribute("Currency")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, sboConsultaAddenda_01.Fields.Item("DocCur").Value.ToString.Trim)

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("YFAI", "Proveedor", "https://www.yfai.com/suppliers")

                    attr = XmlDoc.CreateAttribute("SuppCode")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDIP").Value.ToString.Trim)

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("YFAI", "Pur", "https://www.yfai.com/suppliers")

                    attr = XmlDoc.CreateAttribute("PurchaseOrder")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDPR").Value.ToString.Trim)

                    attr = XmlDoc.CreateAttribute("DeliveryNote")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDEN").Value.ToString.Trim)

                    Level1.AppendChild(Level2)

                    Level0.AppendChild(Level1)

                    XmlDoc.DocumentElement.AppendChild(Level0)

                    XmlDoc.Save(sDirectorioXML)

                End If

                If Addenda = "KBL" Then

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 1 - " + sDirectorioXMLTemp, Variables.Globales.FormasMensajes.BarraEstado)

                    'sDirectorioXML = sDirectorioXML.Replace("SAT", "KBL")
                    'sRuta = sRuta.Replace("SAT", "KBL")

                    If Not Directory.Exists(sRuta) Then
                        Directory.CreateDirectory(sRuta)
                    End If

                    'Funciones.Genericas.MostrarMensaje("Addenda CMX 1 - " + sDirectorioXMLTemp, Variables.Globales.FormasMensajes.BarraEstado)

                    'sDirectorioXML = sDirectorioXML.Replace("SAT", "CHEDRAUI")

                    Dim XmlDoc As XmlDocument = New XmlDocument
                    Dim Level0 As XmlElement = Nothing
                    Dim Level1 As XmlElement = Nothing
                    Dim Level2 As XmlElement = Nothing
                    Dim Level3 As XmlElement = Nothing
                    Dim Level4 As XmlElement = Nothing
                    Dim Level5 As XmlElement = Nothing
                    Dim Level6 As XmlElement = Nothing

                    Dim attr As XmlAttribute = Nothing

                    If File.Exists(sDirectorioXML) Then
                        File.Delete(sDirectorioXML)
                    End If

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 2 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Funciones.Genericas.MostrarMensaje("Generar Ruta Timbrado - " + sDirectorioXMLTemp, Variables.Globales.FormasMensajes.BarraEstado)
                    Funciones.Genericas.MostrarMensaje("Generar Ruta Addenda - " + sDirectorioXML, Variables.Globales.FormasMensajes.BarraEstado)

                    XmlDoc.Load(sDirectorioXMLTemp)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 3 - ", Variables.Globales.FormasMensajes.BarraEstado)


                    Select Case Variables.Globales.DI_API.DbServerType
                        Case BoDataServerTypes.dst_HANADB
                            sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_CMX_01.sql")
                        Case Else
                            sQuery.Value = String.Empty   'Agregar consulta SQL
                    End Select

                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)
                    sQuery.Value = sQuery.Value.Replace("@TO", sTipo)

                    sboConsultaAddenda_01 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_01.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)
                    sboConsultaAddenda_01.MoveFirst()



                    'sboConsultaAddenda_01 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                    'sboConsultaAddenda_01.DoQuery(sQuery)

                    'sboConsultaAddenda_01.MoveFirst()

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 4 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Select Case Variables.Globales.DI_API.DbServerType
                        Case BoDataServerTypes.dst_HANADB
                            sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_CMX_02.sql")
                        Case Else
                            sQuery.Value = String.Empty   'Agregar consulta SQL
                    End Select

                    sQuery.Value = sQuery.Value.Replace("@TO", sTipo)
                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                    sboConsultaAddenda_02 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_02.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)
                    sboConsultaAddenda_02.MoveFirst()

                    sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_Addenda_01.sql")

                    sQuery.Value = sQuery.Value.Replace("@TO", sTipo)
                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                    sboConsultaAddenda_03 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_03.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    sboConsultaAddenda_03.MoveFirst()

                    sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_CMX_04.sql")

                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                    sboConsultaAddenda_04 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_04.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    sboConsultaAddenda_04.MoveFirst()

                    'sboConsultaAddenda_02 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    'sboConsultaAddenda_02.DoQuery(sQuery)

                    'sboConsultaAddenda_02.MoveFirst()

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 5 - ", Variables.Globales.FormasMensajes.BarraEstado)


                    Level0 = XmlDoc.CreateElement("cfdi:Addenda", "http://www.sat.gob.mx/cfd/4")
                    Level0 = XmlDoc.CreateElement("cfdi", "Addenda", "http://www.sat.gob.mx/cfd/4")

                    'Level0 = XmlDoc.CreateElement("cfdi: Addenda", "http://www.sat.gob.mx/cfd/4")
                    'Level0 = XmlDoc.CreateElement("cfdi", "Addenda", "http://www.sat.gob.mx/cfd/4")
                    Level1 = XmlDoc.CreateElement("requestForPayment")

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 6 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Dim mes As String = CStr(CDate(sboConsultaAddenda_01.Fields.Item("DocDate").Value.ToString.Trim).Month)
                    Dim dia As String = CStr(CDate(sboConsultaAddenda_01.Fields.Item("DocDate").Value.ToString.Trim).Day)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 7 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    If mes.Length = 1 Then
                        mes = "0" + mes
                    End If

                    If dia.Length = 1 Then
                        dia = "0" + dia
                    End If

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 8 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    attr = XmlDoc.CreateAttribute("DeliveryDate")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, CStr(CDate(sboConsultaAddenda_01.Fields.Item("DocDate").Value.ToString.Trim).Year) + "-" + mes + "-" + dia)

                    attr = XmlDoc.CreateAttribute("documentStatus")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, "ORIGINAL")

                    attr = XmlDoc.CreateAttribute("documentStructureVersion")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, "AMC7.1")

                    attr = XmlDoc.CreateAttribute("contentVersion")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, "1.3.1")

                    attr = XmlDoc.CreateAttribute("type")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, "SimpleInvoiceType")

                    Level2 = XmlDoc.CreateElement("requestForPaymentIdentification")

                    Level3 = XmlDoc.CreateElement("entityType")
                    Level3.InnerText = "INVOICE"
                    Level2.AppendChild(Level3)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 9 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("uniqueCreatorIdentification")
                    Level3.InnerText = CStr(sboConsultaAddenda_01.Fields.Item("SeriesName").Value.ToString.Trim) + "" + CStr(sboConsultaAddenda_01.Fields.Item("DocNum").Value.ToString.Trim)
                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)


                    Level2 = XmlDoc.CreateElement("specialInstruction")

                    attr = XmlDoc.CreateAttribute("code")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, "AAB")

                    Level3 = XmlDoc.CreateElement("text")
                    'Dim DocTotalLetra As String = CantidadALetras(CDbl(sboConsultaAddenda_01.Fields.Item("DocTotal").Value.ToString.Trim), "M.N.")
                    Level3.InnerText = CStr(sboConsultaAddenda_01.Fields.Item("PymntGroup").Value.ToString.Trim)

                    'Level3.InnerText = DocTotalLetra '"MIL SETECIENTOS SESENTA 88/100 M.N."
                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("specialInstruction")

                    attr = XmlDoc.CreateAttribute("code")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, "PUR")

                    Level3 = XmlDoc.CreateElement("text")
                    'Dim DocTotalLetra As String = CantidadALetras(CDbl(sboConsultaAddenda_01.Fields.Item("DocTotal").Value.ToString.Trim), "M.N.")
                    Level3.InnerText = "PRONTO PAGO GENERA DESCUENTO" '"MIL SETECIENTOS SESENTA 88/100 M.N."
                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("specialInstruction")

                    attr = XmlDoc.CreateAttribute("code")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, "ZZZ")

                    Level3 = XmlDoc.CreateElement("text")
                    Dim DocTotalLetra As String = CantidadALetras(CDbl(sboConsultaAddenda_01.Fields.Item("DocTotal").Value.ToString.Trim), sboConsultaAddenda_04.Fields.Item("DocCur").Value.ToString.Trim)
                    Level3.InnerText = DocTotalLetra '"MIL SETECIENTOS SESENTA 88/100 M.N."
                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)



                    Level2 = XmlDoc.CreateElement("orderIdentification")

                    Level3 = XmlDoc.CreateElement("referenceIdentification")

                    attr = XmlDoc.CreateAttribute("type")
                    Level3.Attributes.Append(attr)
                    Level3.SetAttribute(attr.Name, "ON")

                    Level3.InnerText = sboConsultaAddenda_03.Fields.Item("U_BXP_ADD_CDPR").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 10 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("ReferenceDate")
                    Level3.InnerText = CStr(CDate(sboConsultaAddenda_01.Fields.Item("DocDate").Value.ToString.Trim).Year) + "-" + mes + "-" + dia
                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    'Funciones.Genericas.MostrarMensaje("Addenda CMX 11 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level2 = XmlDoc.CreateElement("AdditionalInformation")
                    Level3 = XmlDoc.CreateElement("referenceIdentification")
                    Level3.InnerText = CStr(sboConsultaAddenda_01.Fields.Item("SeriesName").Value.ToString.Trim) + "" + CStr(sboConsultaAddenda_01.Fields.Item("DocNum").Value.ToString.Trim)

                    attr = XmlDoc.CreateAttribute("type")
                    Level3.Attributes.Append(attr)
                    Level3.SetAttribute(attr.Name, "IV")

                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("referenceIdentification")
                    Level3.InnerText = "0"

                    attr = XmlDoc.CreateAttribute("type")
                    Level3.Attributes.Append(attr)
                    Level3.SetAttribute(attr.Name, "ATZ")

                    Level2.AppendChild(Level3)
                    Level1.AppendChild(Level2)


                    Level2 = XmlDoc.CreateElement("DeliveryNote")
                    Level3 = XmlDoc.CreateElement("referenceIdentification")
                    Level3.InnerText = sboConsultaAddenda_03.Fields.Item("ContraRecibo").Value.ToString.Trim
                    Level2.AppendChild(Level3)
                    Level3 = XmlDoc.CreateElement("ReferenceDate")
                    Level3.InnerText = sboConsultaAddenda_03.Fields.Item("FechaContraRecibo").Value.ToString.Trim
                    Level2.AppendChild(Level3)
                    Level1.AppendChild(Level2)


                    Level2 = XmlDoc.CreateElement("buyer")

                    Level3 = XmlDoc.CreateElement("gln")
                    Level3.InnerText = "0000000000000" 'sboConsultaAddenda_03.Fields.Item("U_EAN_Receptor").Value.ToString.Trim
                    'Level3.InnerText = sboConsultaAddenda_03.Fields.Item("U_EAN_Receptor").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("contactInformation")
                    Level4 = XmlDoc.CreateElement("personOrDepartmentName")
                    Level5 = XmlDoc.CreateElement("text")
                    Level5.InnerText = sboConsultaAddenda_03.Fields.Item("U_EAN_Receptor").Value.ToString.Trim
                    Level4.AppendChild(Level5)
                    Level3.AppendChild(Level4)
                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("seller")

                    Level3 = XmlDoc.CreateElement("gln")
                    'Level3.InnerText = sboConsultaAddenda_03.Fields.Item("U_EAN_Proveedor").Value.ToString.Trim
                    Level3.InnerText = "0000000000000" 'sboConsultaAddenda_03.Fields.Item("U_EAN_Proveedor").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 12 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("alternatePartyIdentification")
                    Level3.InnerText = sboConsultaAddenda_01.Fields.Item("GlblLocNum").Value.ToString.Trim

                    attr = XmlDoc.CreateAttribute("type")
                    Level3.Attributes.Append(attr)
                    Level3.SetAttribute(attr.Name, "SELLER_ASSIGNED_IDENTIFIER_FOR_A_PARTY")
                    'Level3.InnerText = "10924"

                    Level2.AppendChild(Level3)

                    'Level3 = XmlDoc.CreateElement("IndentificaTipoProv")
                    'Level3.InnerText = "2"
                    'Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)
                    'sboConsultaAddenda_04
                    Level2 = XmlDoc.CreateElement("shipTo")
                    Level3 = XmlDoc.CreateElement("gln")
                    Level3.InnerText = "0000000000000" 'sboConsultaAddenda_04.Fields.Item("GlblLocNum").Value.ToString.Trim
                    'Level3.InnerText = sboConsultaAddenda_04.Fields.Item("GlblLocNum").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("nameAndAddress")

                    Level4 = XmlDoc.CreateElement("name")
                    Level4.InnerText = sboConsultaAddenda_04.Fields.Item("ADDRESS").Value.ToString.Trim
                    Level3.AppendChild(Level4)

                    Level4 = XmlDoc.CreateElement("streetAddressOne")
                    Level4.InnerText = sboConsultaAddenda_04.Fields.Item("Street").Value.ToString.Trim
                    Level3.AppendChild(Level4)

                    Level4 = XmlDoc.CreateElement("city")
                    Level4.InnerText = sboConsultaAddenda_04.Fields.Item("City").Value.ToString.Trim
                    Level3.AppendChild(Level4)

                    Level4 = XmlDoc.CreateElement("postalCode")
                    Level4.InnerText = sboConsultaAddenda_04.Fields.Item("ZipCode").Value.ToString.Trim
                    Level3.AppendChild(Level4)

                    Level2.AppendChild(Level3)
                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("currency")

                    attr = XmlDoc.CreateAttribute("currencyISOCode")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, sboConsultaAddenda_04.Fields.Item("DocCur").Value.ToString.Trim)

                    Level3 = XmlDoc.CreateElement("currencyFunction")
                    Level3.InnerText = "BILLING_CURRENCY"
                    Level2.AppendChild(Level3)
                    'DocRate
                    Level3 = XmlDoc.CreateElement("rateOfChange")
                    Level3.InnerText = sboConsultaAddenda_04.Fields.Item("DocRate").Value.ToString.Trim
                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    'Level2 = XmlDoc.CreateElement("TotalLotes")
                    'Level3 = XmlDoc.CreateElement("cantidad")
                    ''U_BXP_ADD_TLOT
                    'Level3.InnerText = sboConsultaAddenda_04.Fields.Item("U_BXP_ADD_TLOT").Value.ToString.Trim
                    'Level2.AppendChild(Level3)
                    'Level1.AppendChild(Level2)

                    'Level2 = XmlDoc.CreateElement("paymentTerms")

                    'attr = XmlDoc.CreateAttribute("PaymentTermsRelationTime")
                    'Level2.Attributes.Append(attr)
                    'Level2.SetAttribute(attr.Name, "REFERENCE_AFTER")

                    'attr = XmlDoc.CreateAttribute("paymentTermsEvent")
                    'Level2.Attributes.Append(attr)
                    'Level2.SetAttribute(attr.Name, "DATE_OF_INVOICE")

                    'Level3 = XmlDoc.CreateElement("netPayment")

                    'attr = XmlDoc.CreateAttribute("netPaymentTermsType")
                    'Level3.Attributes.Append(attr)
                    'Level3.SetAttribute(attr.Name, "BASIC_NET")

                    'Level4 = XmlDoc.CreateElement("paymentTimePeriod")

                    'Level5 = XmlDoc.CreateElement("timePeriodDue")

                    'attr = XmlDoc.CreateAttribute("timePeriod")
                    'Level5.Attributes.Append(attr)
                    'Level5.SetAttribute(attr.Name, "DAYS")

                    'Level6 = XmlDoc.CreateElement("value")
                    'Level6.InnerText = sboConsultaAddenda_01.Fields.Item("ExtraDays").Value.ToString.Trim

                    'Level5.AppendChild(Level6)

                    'Level4.AppendChild(Level5)

                    'Level3.AppendChild(Level4)

                    'Level2.AppendChild(Level3)

                    'Level1.AppendChild(Level2)

                    'Level2 = XmlDoc.CreateElement("shipmentDetail")
                    'Level2.InnerText = "36201"

                    'Level1.AppendChild(Level2)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 13 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    sboConsultaAddenda_02.MoveFirst()

                    For iIndiceAddenda = 0 To sboConsultaAddenda_02.RecordCount - 1
                        Level2 = XmlDoc.CreateElement("lineItem")
                        Level2.InnerText = ""

                        attr = XmlDoc.CreateAttribute("type")
                        Level2.Attributes.Append(attr)
                        Level2.SetAttribute(attr.Name, "SimpleInvoiceLineItemType")

                        Funciones.Genericas.MostrarMensaje("Addenda CMX 13 1 - ", Variables.Globales.FormasMensajes.BarraEstado)

                        attr = XmlDoc.CreateAttribute("number")
                        Level2.Attributes.Append(attr)
                        Level2.SetAttribute(attr.Name, sboConsultaAddenda_02.Fields.Item("VisOrder").Value.ToString.Trim)

                        Level3 = XmlDoc.CreateElement("tradeItemIdentification")

                        Funciones.Genericas.MostrarMensaje("Addenda CMX 13 2 - ", Variables.Globales.FormasMensajes.BarraEstado)

                        Level4 = XmlDoc.CreateElement("gtin")
                        'Level4.InnerText = sboConsultaAddenda_02.Fields.Item("gtin").Value.ToString.Trim
                        Level4.InnerText = "0000000000000" 'sboConsultaAddenda_02.Fields.Item("gtin").Value.ToString.Trim

                        Level3.AppendChild(Level4)

                        Level2.AppendChild(Level3)

                        Funciones.Genericas.MostrarMensaje("Addenda CMX 13 3 - ", Variables.Globales.FormasMensajes.BarraEstado)

                        Level3 = XmlDoc.CreateElement("alternateTradeItemIdentification")
                        Level3.InnerText = sboConsultaAddenda_02.Fields.Item("alternateTradeItemIdentificationnum").Value.ToString.Trim

                        attr = XmlDoc.CreateAttribute("type")
                        Level3.Attributes.Append(attr)
                        Level3.SetAttribute(attr.Name, "SUPPLIER_ASSIGNED")

                        Level2.AppendChild(Level3)

                        'Level3 = XmlDoc.CreateElement("codigoTallaInternoCop")

                        'Funciones.Genericas.MostrarMensaje("Addenda CMX 13 4 - ", Variables.Globales.FormasMensajes.BarraEstado)

                        'Level4 = XmlDoc.CreateElement("codigo")
                        'Level4.InnerText = sboConsultaAddenda_02.Fields.Item("U_BXP_ADD_CODI").Value.ToString.Trim
                        'Level3.AppendChild(Level4)

                        'Funciones.Genericas.MostrarMensaje("Addenda CMX 13 5 - ", Variables.Globales.FormasMensajes.BarraEstado)

                        'Level4 = XmlDoc.CreateElement("talla")
                        'Level4.InnerText = sboConsultaAddenda_02.Fields.Item("U_BXP_ADD_COLO").Value.ToString.Trim
                        'Level3.AppendChild(Level4)

                        'Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("tradeItemDescriptionInformation")

                        attr = XmlDoc.CreateAttribute("language")
                        Level3.Attributes.Append(attr)
                        Level3.SetAttribute(attr.Name, "ES")

                        Funciones.Genericas.MostrarMensaje("Addenda CMX 13 6 - ", Variables.Globales.FormasMensajes.BarraEstado)

                        Level4 = XmlDoc.CreateElement("longText")
                        Level4.InnerText = sboConsultaAddenda_02.Fields.Item("Dscription").Value.ToString.Trim
                        Level3.AppendChild(Level4)

                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("invoicedQuantity")

                        Funciones.Genericas.MostrarMensaje("Addenda CMX 13 7 - ", Variables.Globales.FormasMensajes.BarraEstado)

                        attr = XmlDoc.CreateAttribute("unitOfMeasure")
                        Level3.Attributes.Append(attr)
                        Level3.SetAttribute(attr.Name, sboConsultaAddenda_02.Fields.Item("U_BXP_CFDI_NOMU").Value.ToString.Trim)

                        Funciones.Genericas.MostrarMensaje("Addenda CMX 13 8 - ", Variables.Globales.FormasMensajes.BarraEstado)

                        Level3.InnerText = sboConsultaAddenda_02.Fields.Item("invoicedQuantity").Value.ToString.Trim

                        Level2.AppendChild(Level3)


                        'Level3 = XmlDoc.CreateElement("aditionalQuantity")

                        'attr = XmlDoc.CreateAttribute("QuantityType")
                        'Level3.Attributes.Append(attr)
                        'Level3.SetAttribute(attr.Name, "NUM_CONSUMER_UNITS")

                        'Level3.InnerText = 1 'sboConsultaAddenda_02.Fields.Item("invoicedQuantity").Value.ToString.Trim

                        'Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("grossPrice")

                        Funciones.Genericas.MostrarMensaje("Addenda CMX 13 9 - ", Variables.Globales.FormasMensajes.BarraEstado)

                        Level4 = XmlDoc.CreateElement("Amount")
                        Level4.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_02.Fields.Item("PriceBefDi").Value.ToString.Trim, sError)
                        'Level4.InnerText = sboConsultaAddenda_02.Fields.Item("grossPrice").Value.ToString.Trim

                        Level3.AppendChild(Level4)

                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("netPrice")

                        Funciones.Genericas.MostrarMensaje("Addenda CMX 13 11 - ", Variables.Globales.FormasMensajes.BarraEstado)

                        Level4 = XmlDoc.CreateElement("Amount")
                        Level4.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_02.Fields.Item("Price").Value.ToString.Trim, sError)
                        'Level4.InnerText = sboConsultaAddenda_02.Fields.Item("grossPrice").Value.ToString.Trim

                        Level3.AppendChild(Level4)

                        Level2.AppendChild(Level3)

                        Level3 = XmlDoc.CreateElement("tradeItemTaxInformation")

                        Level4 = XmlDoc.CreateElement("taxTypeDescription")
                        Level4.InnerText = "VAT"

                        Level3.AppendChild(Level4)

                        Level4 = XmlDoc.CreateElement("tradeItemTaxAmount")


                        Level5 = XmlDoc.CreateElement("taxPercentage")

                        Level5.InnerText = sboConsultaAddenda_02.Fields.Item("taxPercentage").Value.ToString.Trim

                        Level4.AppendChild(Level5)


                        Level5 = XmlDoc.CreateElement("taxAmount")

                        Level5.InnerText = sboConsultaAddenda_02.Fields.Item("taxAmount").Value.ToString.Trim

                        Level4.AppendChild(Level5)


                        Level3.AppendChild(Level4)



                        Level4 = XmlDoc.CreateElement("taxCategory")
                        Level4.InnerText = "TRANSFERIDO"
                        Level3.AppendChild(Level4)


                        ''attr = XmlDoc.CreateAttribute("type")
                        ''Level4.Attributes.Append(attr)
                        ''Level4.SetAttribute(attr.Name, "ON")

                        Level2.AppendChild(Level3)


                        '---------------------------------------------------------------------------------

                        'Level3 = XmlDoc.CreateElement("tradeItemTaxInformation")

                        'Level4 = XmlDoc.CreateElement("taxTypeDescription")
                        'Level4.InnerText = "GST"

                        'Level3.AppendChild(Level4)

                        'Level4 = XmlDoc.CreateElement("tradeItemTaxAmount")

                        'Level5 = XmlDoc.CreateElement("taxPercentage")

                        'Level5.InnerText = "0.00"

                        'Level4.AppendChild(Level5)

                        'Level5 = XmlDoc.CreateElement("taxAmount")

                        'Level5.InnerText = "0.00"

                        'Level4.AppendChild(Level5)

                        'Level3.AppendChild(Level4)

                        'Level4 = XmlDoc.CreateElement("taxCategory")
                        'Level4.InnerText = "TRANSFERIDO"
                        'Level3.AppendChild(Level4)
                        ''attr = XmlDoc.CreateAttribute("type")
                        ''Level4.Attributes.Append(attr)
                        ''Level4.SetAttribute(attr.Name, "ON")

                        'Level2.AppendChild(Level3)

                        'Level3 = XmlDoc.CreateElement("allowanceCharge")
                        'attr = XmlDoc.CreateAttribute("allowanceChargeType")
                        'Level3.Attributes.Append(attr)
                        'Level3.SetAttribute(attr.Name, "ALLOWANCE_GLOBAL")

                        'Level4 = XmlDoc.CreateElement("specialServicesType")
                        'Level4.InnerText = "PAD"

                        'Level3.AppendChild(Level4)

                        Funciones.Genericas.MostrarMensaje("Addenda CMX 13 12 - ", Variables.Globales.FormasMensajes.BarraEstado)

                        'Level4 = XmlDoc.CreateElement("monetaryAmountOrPercentage")

                        'Level5 = XmlDoc.CreateElement("percentagePerUnit")
                        'Level5.InnerText = sboConsultaAddenda_02.Fields.Item("DiscPrcnt").Value.ToString.Trim

                        'Level4.AppendChild(Level5)

                        'Level5 = XmlDoc.CreateElement("ratePerUnit")

                        'Funciones.Genericas.MostrarMensaje("Addenda CMX 13 13 - ", Variables.Globales.FormasMensajes.BarraEstado)

                        'Level6 = XmlDoc.CreateElement("amountPerUnit")
                        'Level6.InnerText = sboConsultaAddenda_02.Fields.Item("DifLine").Value.ToString.Trim

                        'Level5.AppendChild(Level6)

                        'Level4.AppendChild(Level5)

                        'Level3.AppendChild(Level4)

                        'Level2.AppendChild(Level3)

                        '---------------------------------------------------------------------------------

                        '---------------------------------------------------------------------------------

                        'Level3 = XmlDoc.CreateElement("palletInformation")

                        'Level4 = XmlDoc.CreateElement("description")
                        'Level4.InnerText = ""

                        'attr = XmlDoc.CreateAttribute("type")
                        'Level4.Attributes.Append(attr)
                        'Level4.SetAttribute(attr.Name, "")
                        'Level3.AppendChild(Level4)

                        'Level4 = XmlDoc.CreateElement("transport")

                        'Level5 = XmlDoc.CreateElement("methodOfPayment")
                        'Level5.InnerText = ""
                        ''Level5.InnerText = sboConsultaAddenda_02.Fields.Item("LineTotal").Value.ToString.Trim

                        'Level4.AppendChild(Level5)

                        'Level3.AppendChild(Level4)

                        'Funciones.Genericas.MostrarMensaje("Addenda CMX 13 14 - ", Variables.Globales.FormasMensajes.BarraEstado)

                        'Level4 = XmlDoc.CreateElement("prepactCant")
                        'Level4.InnerText = sboConsultaAddenda_02.Fields.Item("U_BXP_ADD_PCAN").Value.ToString.Trim
                        'Level3.AppendChild(Level4)


                        ''---------------------------------------------------------------------------------

                        'Level2.AppendChild(Level3)


                        Level3 = XmlDoc.CreateElement("totalLineAmount")

                        Level4 = XmlDoc.CreateElement("grossAmount")

                        Funciones.Genericas.MostrarMensaje("Addenda CMX 13 15 - ", Variables.Globales.FormasMensajes.BarraEstado)

                        Level5 = XmlDoc.CreateElement("Amount")
                        Level5.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_02.Fields.Item("TotalFrgn").Value.ToString.Trim, sError)

                        ''Level5.InnerText = sboConsultaAddenda_02.Fields.Item("LineTotal").Value.ToString.Trim

                        Level4.AppendChild(Level5)

                        Level3.AppendChild(Level4)

                        Level4 = XmlDoc.CreateElement("netAmount")

                        Funciones.Genericas.MostrarMensaje("Addenda CMX 13 16 - ", Variables.Globales.FormasMensajes.BarraEstado)

                        Level5 = XmlDoc.CreateElement("Amount")
                        Level5.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_02.Fields.Item("LineTotal").Value.ToString.Trim, sError)
                        ''Level5.InnerText = sboConsultaAddenda_02.Fields.Item("LineTotal").Value.ToString.Trim

                        Level4.AppendChild(Level5)

                        Level3.AppendChild(Level4)

                        Level2.AppendChild(Level3)

                        Level1.AppendChild(Level2)

                        sboConsultaAddenda_02.MoveNext()


                    Next

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 14 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level2 = XmlDoc.CreateElement("totalAmount")

                    Level3 = XmlDoc.CreateElement("Amount")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("BaseAmount").Value.ToString.Trim, sError)
                    ''Level3.InnerText = sboConsultaAddenda_01.Fields.Item("BaseAmount").Value.ToString.Trim

                    Level2.AppendChild(Level3)
                    Level1.AppendChild(Level2)

                    'Level2 = XmlDoc.CreateElement("TotalAllowanceCharge")

                    'attr = XmlDoc.CreateAttribute("allowanceOrChargeType")
                    'Level2.Attributes.Append(attr)
                    'Level2.SetAttribute(attr.Name, "ALLOWANCE")

                    'Level3 = XmlDoc.CreateElement("specialServicesType")
                    'Level3.InnerText = "TD"
                    'Level2.AppendChild(Level3)

                    'Level3 = XmlDoc.CreateElement("Amount")
                    'Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("Descuento").Value.ToString.Trim, sError)
                    ''Level3.InnerText = sboConsultaAddenda_01.Fields.Item("Descuento").Value.ToString.Trim

                    'Level2.AppendChild(Level3)
                    'Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("baseAmount")

                    Level3 = XmlDoc.CreateElement("Amount")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("BaseAmount").Value.ToString.Trim, sError)
                    'Level3.InnerText = sboConsultaAddenda_01.Fields.Item("BaseAmount").Value.ToString.Trim

                    Level2.AppendChild(Level3)
                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("tax")

                    attr = XmlDoc.CreateAttribute("type")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, "VAT")

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 15 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("taxPercentage")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("TaxRate").Value.ToString.Trim, sError)
                    'Level3.InnerText = sboConsultaAddenda_01.Fields.Item("TaxRate").Value.ToString.Trim

                    Level2.AppendChild(Level3)



                    Funciones.Genericas.MostrarMensaje("Addenda CMX 16 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("taxAmount")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("taxAmount").Value.ToString.Trim, sError)
                    'Level3.InnerText = sboConsultaAddenda_01.Fields.Item("taxAmount").Value.ToString.Trim

                    Level2.AppendChild(Level3)

                    Level3 = XmlDoc.CreateElement("taxCategory")
                    Level3.InnerText = "TRANSFERIDO"

                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    'Level2 = XmlDoc.CreateElement("tax")

                    'attr = XmlDoc.CreateAttribute("type")
                    'Level2.Attributes.Append(attr)
                    'Level2.SetAttribute(attr.Name, "GST")

                    'Funciones.Genericas.MostrarMensaje("Addenda CMX 15 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    'Level3 = XmlDoc.CreateElement("taxPercentage")
                    'Level3.InnerText = "0.00"
                    ''Level3.InnerText = sboConsultaAddenda_01.Fields.Item("TaxRate").Value.ToString.Trim

                    'Level2.AppendChild(Level3)



                    'Funciones.Genericas.MostrarMensaje("Addenda CMX 16 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    'Level3 = XmlDoc.CreateElement("taxAmount")
                    'Level3.InnerText = "0.00"
                    ''Level3.InnerText = sboConsultaAddenda_01.Fields.Item("taxAmount").Value.ToString.Trim

                    'Level2.AppendChild(Level3)

                    'Level3 = XmlDoc.CreateElement("taxCategory")
                    'Level3.InnerText = "TRANSFERIDO"

                    'Level2.AppendChild(Level3)

                    'Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("payableAmount")

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 17 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("Amount")
                    Level3.InnerText = Funciones.Genericas.ColocaDecimales_StrToStr(2, sboConsultaAddenda_01.Fields.Item("DocTotal").Value.ToString.Trim, sError)
                    'Level3.InnerText = sboConsultaAddenda_01.Fields.Item("DocTotal").Value.ToString.Trim

                    Level2.AppendChild(Level3)
                    Level1.AppendChild(Level2)

                    Level0.AppendChild(Level1)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 18 - ", Variables.Globales.FormasMensajes.BarraEstado)

                    XmlDoc.DocumentElement.AppendChild(Level0)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 18 - " + sDirectorioXML, Variables.Globales.FormasMensajes.BarraEstado)

                    XmlDoc.Save(sDirectorioXML)

                    Funciones.Genericas.MostrarMensaje("Addenda CMX 19 - ", Variables.Globales.FormasMensajes.BarraEstado)

                End If

                If Addenda = "MBE" Then
                    Dim XmlDoc As XmlDocument = New XmlDocument
                    Dim Level0 As XmlElement = Nothing
                    Dim Level1 As XmlElement = Nothing
                    Dim Level2 As XmlElement = Nothing
                    Dim Level3 As XmlElement = Nothing

                    Dim attr As XmlAttribute = Nothing

                    'sDirectorioXML = sDirectorioXML.Replace("SAT", "MBE")
                    'sRuta = sRuta.Replace("SAT", "MBE")

                    If File.Exists(sDirectorioXML) Then
                        File.Delete(sDirectorioXML)
                    End If

                    Funciones.Genericas.MostrarMensaje("Generar Ruta Timbrado - " + sDirectorioXMLTemp, Variables.Globales.FormasMensajes.BarraEstado)
                    Funciones.Genericas.MostrarMensaje("Generar Ruta Addenda - " + sDirectorioXML, Variables.Globales.FormasMensajes.BarraEstado)

                    XmlDoc.Load(sDirectorioXMLTemp)


                    Select Case Variables.Globales.DI_API.DbServerType
                        Case BoDataServerTypes.dst_HANADB
                            sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_CMX_01.sql")
                        Case Else
                            sQuery.Value = String.Empty   'Agregar consulta SQL
                    End Select

                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)
                    sQuery.Value = sQuery.Value.Replace("@TO", sTipo)

                    sboConsultaAddenda_01 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_01.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)
                    sboConsultaAddenda_01.MoveFirst()


                    Select Case Variables.Globales.DI_API.DbServerType
                        Case BoDataServerTypes.dst_HANADB
                            sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_CMX_04.sql")
                        Case Else
                            sQuery.Value = String.Empty   'Agregar consulta SQL
                    End Select

                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)
                    sQuery.Value = sQuery.Value.Replace("@TO", sTipo)

                    sboConsultaAddenda_02 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_02.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)
                    sboConsultaAddenda_02.MoveFirst()

                    Select Case Variables.Globales.DI_API.DbServerType
                        Case BoDataServerTypes.dst_HANADB
                            sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_CMX_02.sql")
                        Case Else
                            sQuery.Value = String.Empty   'Agregar consulta SQL
                    End Select

                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)
                    sQuery.Value = sQuery.Value.Replace("@TO", sTipo)

                    sboConsultaAddenda_03 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsultaAddenda_03.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)
                    sboConsultaAddenda_03.MoveFirst()


                    'sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_IMB_01.sql")

                    'sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                    'sboConsultaAddenda_01 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                    'sboConsultaAddenda_01.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    'sboConsultaAddenda_01.MoveFirst()

                    Funciones.Genericas.MostrarMensaje("Generar Addenda MAbe - ", Variables.Globales.FormasMensajes.BarraEstado)


                    Level0 = XmlDoc.CreateElement("cfdi", "Addenda", "http://www.sat.gob.mx/cfd/4")

                    Level1 = XmlDoc.CreateElement("mabe", "Factura", "https://recepcionfe.mabempresa.com/cfd/addenda/v1")
                    'Level1 = XmlDoc.CreateElement("mabe", "Factura", "https://recepcionfe.mabempresa.com/cfd/addenda/v1")

                    attr = XmlDoc.CreateAttribute("version")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, "1.0")

                    attr = XmlDoc.CreateAttribute("tipoDocumento")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, "FACTURA")

                    attr = XmlDoc.CreateAttribute("folio")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, sboConsultaAddenda_01.Fields.Item("SeriesName").Value.ToString.Trim + "" + sboConsultaAddenda_01.Fields.Item("DocNum").Value.ToString.Trim) '"F.22593")

                    Funciones.Genericas.MostrarMensaje("Generar Addenda MAbe - 1", Variables.Globales.FormasMensajes.BarraEstado)

                    attr = XmlDoc.CreateAttribute("fecha")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, CDate(sboConsultaAddenda_01.Fields.Item("DocDate").Value.ToString.Trim).ToString("yyyy-MM-dd"))

                    Funciones.Genericas.MostrarMensaje("Generar Addenda MAbe - 2", Variables.Globales.FormasMensajes.BarraEstado)

                    attr = XmlDoc.CreateAttribute("ordenCompra")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, sboConsultaAddenda_01.Fields.Item("NumAtCard").Value.ToString.Trim)

                    Funciones.Genericas.MostrarMensaje("Generar Addenda MAbe - 3", Variables.Globales.FormasMensajes.BarraEstado)

                    attr = XmlDoc.CreateAttribute("referencia1")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, sboConsultaAddenda_01.Fields.Item("SeriesName").Value.ToString.Trim + "" + sboConsultaAddenda_01.Fields.Item("DocNum").Value.ToString.Trim) '"F.22593")

                    Funciones.Genericas.MostrarMensaje("Generar Addenda MAbe - 4", Variables.Globales.FormasMensajes.BarraEstado)

                    attr = XmlDoc.CreateAttribute("referencia2")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, "NA")

                    'Level1.AppendChild(Level2)
                    Level2 = XmlDoc.CreateElement("mabe", "Moneda", "https://recepcionfe.mabempresa.com/cfd/addenda/v1")

                    attr = XmlDoc.CreateAttribute("tipoMoneda")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, sboConsultaAddenda_01.Fields.Item("DocCur").Value.ToString.Trim)

                    Funciones.Genericas.MostrarMensaje("Generar Addenda MAbe - 5", Variables.Globales.FormasMensajes.BarraEstado)

                    attr = XmlDoc.CreateAttribute("tipoCambio")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, FormatNumber(CDbl(sboConsultaAddenda_01.Fields.Item("DocRate").Value.ToString.Trim), 4))

                    Funciones.Genericas.MostrarMensaje("Generar Addenda MAbe - 6", Variables.Globales.FormasMensajes.BarraEstado)

                    attr = XmlDoc.CreateAttribute("importeConLetra")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, CantidadALetras(CDbl(sboConsultaAddenda_01.Fields.Item("DocTotal").Value.ToString.Trim), sboConsultaAddenda_01.Fields.Item("DocCur").Value.ToString.Trim))

                    Funciones.Genericas.MostrarMensaje("Generar Addenda MAbe - 8", Variables.Globales.FormasMensajes.BarraEstado)

                    Level1.AppendChild(Level2)



                    Level2 = XmlDoc.CreateElement("mabe", "Proveedor", "https://recepcionfe.mabempresa.com/cfd/addenda/v1")

                    attr = XmlDoc.CreateAttribute("codigo")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, sboConsultaAddenda_01.Fields.Item("GlblLocNum").Value.ToString.Trim)

                    Funciones.Genericas.MostrarMensaje("Generar Addenda MAbe - 9", Variables.Globales.FormasMensajes.BarraEstado)

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("mabe", "Entrega", "https://recepcionfe.mabempresa.com/cfd/addenda/v1")

                    attr = XmlDoc.CreateAttribute("plantaEntrega")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, sboConsultaAddenda_02.Fields.Item("U_BXP_ADD_STIEN").Value.ToString.Trim)

                    Funciones.Genericas.MostrarMensaje("Generar Addenda MAbe - 10", Variables.Globales.FormasMensajes.BarraEstado)

                    attr = XmlDoc.CreateAttribute("calle")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, sboConsultaAddenda_02.Fields.Item("Street").Value.ToString.Trim)

                    Funciones.Genericas.MostrarMensaje("Generar Addenda MAbe - 11", Variables.Globales.FormasMensajes.BarraEstado)

                    attr = XmlDoc.CreateAttribute("noExterior")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, "")

                    attr = XmlDoc.CreateAttribute("codigoPostal")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, sboConsultaAddenda_02.Fields.Item("ZipCode").Value.ToString.Trim)

                    Funciones.Genericas.MostrarMensaje("Generar Addenda MAbe - 12", Variables.Globales.FormasMensajes.BarraEstado)

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("mabe", "Detalles", "https://recepcionfe.mabempresa.com/cfd/addenda/v1")

                    For iIndiceAddenda = 0 To sboConsultaAddenda_03.RecordCount - 1
                        Level3 = XmlDoc.CreateElement("mabe", "Detalle", "https://recepcionfe.mabempresa.com/cfd/addenda/v1")

                        Funciones.Genericas.MostrarMensaje("Generar Addenda MAbe - 12 1", Variables.Globales.FormasMensajes.BarraEstado)

                        attr = XmlDoc.CreateAttribute("noLineaArticulo")
                        Level3.Attributes.Append(attr)
                        Level3.SetAttribute(attr.Name, sboConsultaAddenda_03.Fields.Item("VisOrder").Value.ToString.Trim)

                        Funciones.Genericas.MostrarMensaje("Generar Addenda MAbe - 12 2", Variables.Globales.FormasMensajes.BarraEstado)

                        attr = XmlDoc.CreateAttribute("codigoArticulo")
                        Level3.Attributes.Append(attr)
                        Level3.SetAttribute(attr.Name, sboConsultaAddenda_03.Fields.Item("alternateTradeItemIdentificationnum").Value.ToString.Trim)

                        Funciones.Genericas.MostrarMensaje("Generar Addenda MAbe - 12 3", Variables.Globales.FormasMensajes.BarraEstado)

                        attr = XmlDoc.CreateAttribute("descripcion")
                        Level3.Attributes.Append(attr)
                        Level3.SetAttribute(attr.Name, sboConsultaAddenda_03.Fields.Item("Dscription").Value.ToString.Trim)

                        Funciones.Genericas.MostrarMensaje("Generar Addenda MAbe - 12 4", Variables.Globales.FormasMensajes.BarraEstado)

                        attr = XmlDoc.CreateAttribute("unidad")
                        Level3.Attributes.Append(attr)
                        Level3.SetAttribute(attr.Name, sboConsultaAddenda_03.Fields.Item("unitOfMeasure").Value.ToString.Trim)

                        Funciones.Genericas.MostrarMensaje("Generar Addenda MAbe - 12 5", Variables.Globales.FormasMensajes.BarraEstado)

                        attr = XmlDoc.CreateAttribute("cantidad")
                        Level3.Attributes.Append(attr)
                        Level3.SetAttribute(attr.Name, sboConsultaAddenda_03.Fields.Item("invoicedQuantity").Value.ToString.Trim)

                        Funciones.Genericas.MostrarMensaje("Generar Addenda MAbe - 12 6", Variables.Globales.FormasMensajes.BarraEstado)

                        attr = XmlDoc.CreateAttribute("precioSinIva")
                        Level3.Attributes.Append(attr)
                        Level3.SetAttribute(attr.Name, FormatNumber(CDbl(sboConsultaAddenda_03.Fields.Item("Price").Value.ToString.Trim), 2))

                        attr = XmlDoc.CreateAttribute("precioConIva")
                        Level3.Attributes.Append(attr)
                        Level3.SetAttribute(attr.Name, FormatNumber(CDbl(sboConsultaAddenda_03.Fields.Item("Price").Value.ToString.Trim) * 1.16, 2))

                        attr = XmlDoc.CreateAttribute("importeSinIva")
                        Level3.Attributes.Append(attr)
                        Level3.SetAttribute(attr.Name, FormatNumber(CDbl(sboConsultaAddenda_03.Fields.Item("TotalFrgn").Value.ToString.Trim), 2))

                        attr = XmlDoc.CreateAttribute("importeConIva")
                        Level3.Attributes.Append(attr)
                        Level3.SetAttribute(attr.Name, FormatNumber(CDbl(sboConsultaAddenda_03.Fields.Item("TotalFrgn").Value.ToString.Trim) * 1.16, 2))

                        Level2.AppendChild(Level3)
                    Next



                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("mabe", "Descuentos", "https://recepcionfe.mabempresa.com/cfd/addenda/v1")

                    attr = XmlDoc.CreateAttribute("tipo")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, "NA")

                    attr = XmlDoc.CreateAttribute("descripcion")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, "NA")

                    attr = XmlDoc.CreateAttribute("importe")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, "0.00")

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("mabe", "Subtotal", "https://recepcionfe.mabempresa.com/cfd/addenda/v1")

                    attr = XmlDoc.CreateAttribute("importe")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, FormatNumber(CDbl(sboConsultaAddenda_01.Fields.Item("BaseAmount").Value.ToString.Trim), 2))

                    Funciones.Genericas.MostrarMensaje("Generar Addenda MAbe - 13", Variables.Globales.FormasMensajes.BarraEstado)

                    Level1.AppendChild(Level2)

                    Funciones.Genericas.MostrarMensaje("Generar Addenda MAbe - 13 1", Variables.Globales.FormasMensajes.BarraEstado)

                    Level2 = XmlDoc.CreateElement("mabe", "Traslados", "https://recepcionfe.mabempresa.com/cfd/addenda/v1")

                    Funciones.Genericas.MostrarMensaje("Generar Addenda MAbe - 13 2", Variables.Globales.FormasMensajes.BarraEstado)

                    Level3 = XmlDoc.CreateElement("mabe", "Traslado", "https://recepcionfe.mabempresa.com/cfd/addenda/v1")

                    Funciones.Genericas.MostrarMensaje("Generar Addenda MAbe - 13 3", Variables.Globales.FormasMensajes.BarraEstado)

                    attr = XmlDoc.CreateAttribute("tipo")
                    Level3.Attributes.Append(attr)
                    Level3.SetAttribute(attr.Name, "IVA")

                    Funciones.Genericas.MostrarMensaje("Generar Addenda MAbe - 13 4", Variables.Globales.FormasMensajes.BarraEstado)

                    attr = XmlDoc.CreateAttribute("tasa")
                    Level3.Attributes.Append(attr)
                    Level3.SetAttribute(attr.Name, FormatNumber(CDbl(sboConsultaAddenda_01.Fields.Item("TaxRate").Value.ToString.Trim)))

                    Funciones.Genericas.MostrarMensaje("Generar Addenda MAbe - 14", Variables.Globales.FormasMensajes.BarraEstado)

                    attr = XmlDoc.CreateAttribute("importe")
                    Level3.Attributes.Append(attr)
                    Level3.SetAttribute(attr.Name, FormatNumber(CDbl(sboConsultaAddenda_01.Fields.Item("taxAmount").Value.ToString.Trim)))

                    Funciones.Genericas.MostrarMensaje("Generar Addenda MAbe - 15", Variables.Globales.FormasMensajes.BarraEstado)

                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("mabe", "Total", "https://recepcionfe.mabempresa.com/cfd/addenda/v1")

                    attr = XmlDoc.CreateAttribute("importe")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, FormatNumber(CDbl(sboConsultaAddenda_01.Fields.Item("DocTotal").Value.ToString.Trim), 2))

                    Funciones.Genericas.MostrarMensaje("Generar Addenda MAbe - 16", Variables.Globales.FormasMensajes.BarraEstado)

                    Level1.AppendChild(Level2)

                    Level0.AppendChild(Level1)

                    XmlDoc.DocumentElement.AppendChild(Level0)

                    XmlDoc.Save(sDirectorioXML)

                End If

                If Addenda = "PCO" Then
                    Dim XmlDoc As XmlDocument = New XmlDocument
                    Dim Level0 As XmlElement = Nothing
                    Dim Level1 As XmlElement = Nothing
                    Dim Level2 As XmlElement = Nothing
                    Dim Level3 As XmlElement = Nothing
                    Dim Level4 As XmlElement = Nothing

                    Dim attr As XmlAttribute = Nothing

                    If File.Exists(sDirectorioXML) Then
                        File.Delete(sDirectorioXML)
                    End If

                    Funciones.Genericas.MostrarMensaje("Generar Ruta Timbrado - " + sDirectorioXMLTemp, Variables.Globales.FormasMensajes.BarraEstado)
                    Funciones.Genericas.MostrarMensaje("Generar Ruta Addenda - " + sDirectorioXML, Variables.Globales.FormasMensajes.BarraEstado)

                    XmlDoc.Load(sDirectorioXMLTemp)


                    sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_PEPSICO_01.sql")

                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                    sboConsultaAddenda_01 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                    sboConsultaAddenda_01.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    sboConsultaAddenda_01.MoveFirst()


                    sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_PEPSICO_02.sql")

                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                    sboConsultaAddenda_02 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                    sboConsultaAddenda_02.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    sboConsultaAddenda_02.MoveFirst()




                    Level0 = XmlDoc.CreateElement("cfdi", "Addenda", "http://www.sat.gob.mx/cfd/4")

                    Level1 = XmlDoc.CreateElement("RequestCFD")

                    attr = XmlDoc.CreateAttribute("tipo")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, "AddendaPCO")

                    attr = XmlDoc.CreateAttribute("version")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, "2.0")

                    attr = XmlDoc.CreateAttribute("idPedido")
                    Level1.Attributes.Append(attr)
                    Level1.SetAttribute(attr.Name, sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDPR").Value.ToString.Trim)

                    Level2 = XmlDoc.CreateElement("Documento")

                    attr = XmlDoc.CreateAttribute("folioUUID")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, sboConsultaAddenda_01.Fields.Item("U_BXP_INM_UUID").Value.ToString.Trim)

                    attr = XmlDoc.CreateAttribute("tipoDoc")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, "1")

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("Proveedor")

                    attr = XmlDoc.CreateAttribute("idProveedor")
                    Level2.Attributes.Append(attr)
                    Level2.SetAttribute(attr.Name, sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_CDIP").Value.ToString.Trim)

                    Level1.AppendChild(Level2)

                    Level2 = XmlDoc.CreateElement("Recepciones")

                    Level3 = XmlDoc.CreateElement("Recepcion")

                    attr = XmlDoc.CreateAttribute("idRecepcion")
                    Level3.Attributes.Append(attr)
                    Level3.SetAttribute(attr.Name, sboConsultaAddenda_01.Fields.Item("U_BXP_ADD_PSRC").Value.ToString.Trim)

                    For iIndiceAddenda = 0 To sboConsultaAddenda_02.RecordCount - 1
                        Level4 = XmlDoc.CreateElement("Concepto")

                        attr = XmlDoc.CreateAttribute("importe")
                        Level4.Attributes.Append(attr)
                        Level4.SetAttribute(attr.Name, CDbl(sboConsultaAddenda_02.Fields.Item("Importe").Value.ToString.Trim).ToString("0.00"))

                        attr = XmlDoc.CreateAttribute("valorUnitario")
                        Level4.Attributes.Append(attr)
                        Level4.SetAttribute(attr.Name, CDbl(sboConsultaAddenda_02.Fields.Item("ValorUnitario").Value.ToString.Trim).ToString("0.00"))

                        attr = XmlDoc.CreateAttribute("cantidad")
                        Level4.Attributes.Append(attr)
                        Level4.SetAttribute(attr.Name, CDbl(sboConsultaAddenda_02.Fields.Item("Cantidad").Value.ToString.Trim).ToString("0.00"))

                        attr = XmlDoc.CreateAttribute("descripcion")
                        Level4.Attributes.Append(attr)
                        Level4.SetAttribute(attr.Name, sboConsultaAddenda_02.Fields.Item("Descripcion").Value.ToString.Trim)

                        attr = XmlDoc.CreateAttribute("unidad")
                        Level4.Attributes.Append(attr)
                        Level4.SetAttribute(attr.Name, sboConsultaAddenda_02.Fields.Item("ClaveUnidad").Value.ToString.Trim)

                        Level3.AppendChild(Level4)

                        sboConsultaAddenda_02.MoveNext()
                    Next



                    Level2.AppendChild(Level3)

                    Level1.AppendChild(Level2)

                    Level0.AppendChild(Level1)

                    XmlDoc.DocumentElement.AppendChild(Level0)

                    XmlDoc.Save(sDirectorioXML)

                End If

                'Actualizamos datos en UDO de CFDI
                '
                Funciones.Genericas.MostrarMensaje("Timbrando Addenda " + sDirectorioXML, Variables.Globales.FormasMensajes.BarraEstado)


                If Not ActualizaDatosAddenda(sDirectorioXML, bVentanaCargada, sFormaUID, sError) Then
                    Return False
                End If

                Return True
            Catch ex As Exception

                Funciones.Genericas.MostrarMensaje("Timbrando 9 ", Variables.Globales.FormasMensajes.BarraEstado)

                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                    Funciones.Genericas.MostrarMensaje("Timbrando 10 ", Variables.Globales.FormasMensajes.BarraEstado)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                    Funciones.Genericas.MostrarMensaje("Timbrando 11 ", Variables.Globales.FormasMensajes.BarraEstado)
                End If



                Return False
            Finally
                'Funciones.Genericas.LiberaObjeto(sboConsulta)
            End Try
        End Function


        Public Function CantidadALetras(ByVal XNumero As Decimal, ByVal XMoneda As String) As String
            Dim XlnEntero As Integer
            Dim XlcRetorno As String
            Dim XlnTerna As Integer
            Dim XlcCadena As String
            Dim XlnUnidades As Integer
            Dim XlnDecenas As Integer
            Dim XlnCentenas As Integer
            Dim XlnFraccion As Integer
            Dim Xresultado As String

            XlnEntero = Math.Truncate(XNumero)
            XlnFraccion = (XNumero - XlnEntero) * 100
            XlcRetorno = ""
            XlnTerna = 1

            While (XlnEntero > 0)

                'Recorro terna por terna
                XlcCadena = ""
                XlnUnidades = XlnEntero Mod 10
                XlnEntero = Math.Floor(XlnEntero / 10)
                XlnDecenas = XlnEntero Mod 10
                XlnEntero = Math.Floor(XlnEntero / 10)
                XlnCentenas = XlnEntero Mod 10
                XlnEntero = Math.Floor(XlnEntero / 10)

                'Analizo las unidades
                Select Case True ' UNIDADES
                    Case XlnUnidades = 1 And XlnTerna = 1
                        XlcCadena = "UN " & XlcCadena
                    Case XlnUnidades = 1 And XlnTerna <> 1
                        XlcCadena = XlcCadena
                    Case XlnUnidades = 2
                        XlcCadena = "DOS " & XlcCadena
                    Case XlnUnidades = 3
                        XlcCadena = "TRES " & XlcCadena
                    Case XlnUnidades = 4
                        XlcCadena = "CUATRO " & XlcCadena
                    Case XlnUnidades = 5
                        XlcCadena = "CINCO " & XlcCadena
                    Case XlnUnidades = 6
                        XlcCadena = "SEIS " & XlcCadena
                    Case XlnUnidades = 7
                        XlcCadena = "SIETE " & XlcCadena
                    Case XlnUnidades = 8
                        XlcCadena = "OCHO " & XlcCadena
                    Case XlnUnidades = 9
                        XlcCadena = "NUEVE " & XlcCadena
                    Case Else
                        XlcCadena = XlcCadena
                End Select 'UNIDADES

                'Analizo las decenas
                Select Case True 'DECENAS
                    Case XlnDecenas = 1
                        Select Case XlnUnidades
                            Case 0
                                XlcCadena = "DIEZ "
                            Case 1
                                XlcCadena = "ONCE "
                            Case 2
                                XlcCadena = "DOCE "
                            Case 3
                                XlcCadena = "TRECE "
                            Case 4
                                XlcCadena = "CATORCE "
                            Case 5
                                XlcCadena = "QUINCE"
                            Case Else
                                XlcCadena = "DIECI" & XlcCadena
                        End Select
                    Case XlnDecenas = 2 And XlnUnidades = 0
                        XlcCadena = "VEINTE " & XlcCadena
                    Case XlnDecenas = 2 And XlnUnidades <> 0
                        XlcCadena = "VEINTI" & XlcCadena
                    Case XlnDecenas = 3 And XlnUnidades = 0
                        XlcCadena = "TREINTA " & XlcCadena
                    Case XlnDecenas = 3 And XlnUnidades <> 0
                        XlcCadena = "TREINTA Y " & XlcCadena
                    Case XlnDecenas = 4 And XlnUnidades = 0
                        XlcCadena = "CUARENTA " & XlcCadena
                    Case XlnDecenas = 4 And XlnUnidades <> 0
                        XlcCadena = "CUARENTA Y " & XlcCadena
                    Case XlnDecenas = 5 And XlnUnidades = 0
                        XlcCadena = "CINCUENTA " & XlcCadena
                    Case XlnDecenas = 5 And XlnUnidades <> 0
                        XlcCadena = "CINCUENTA Y " & XlcCadena
                    Case XlnDecenas = 6 And XlnUnidades = 0
                        XlcCadena = "SESENTA " & XlcCadena
                    Case XlnDecenas = 6 And XlnUnidades <> 0
                        XlcCadena = "SESENTA Y " & XlcCadena
                    Case XlnDecenas = 7 And XlnUnidades = 0
                        XlcCadena = "SETENTA " & XlcCadena
                    Case XlnDecenas = 7 And XlnUnidades <> 0
                        XlcCadena = "SETENTA Y " & XlcCadena
                    Case XlnDecenas = 8 And XlnUnidades = 0
                        XlcCadena = "OCHENTA " & XlcCadena
                    Case XlnDecenas = 8 And XlnUnidades <> 0
                        XlcCadena = "OCHENTA Y " & XlcCadena
                    Case XlnDecenas = 9 And XlnUnidades = 0
                        XlcCadena = "NOVENTA " & XlcCadena
                    Case XlnDecenas = 9 And XlnUnidades <> 0
                        XlcCadena = "NOVENTA Y " & XlcCadena
                    Case Else
                        XlcCadena = XlcCadena
                End Select 'DECENAS

                ' Analizo las centenas
                Select Case True ' CENTENAS
                    Case XlnCentenas = 1 And XlnUnidades = 0 And XlnDecenas = 0
                        XlcCadena = "CIEN " & XlcCadena
                    Case XlnCentenas = 1 And Not (XlnUnidades = 0 And XlnDecenas = 0)
                        XlcCadena = "CIENTO " & XlcCadena
                    Case XlnCentenas = 2
                        XlcCadena = "DOSCIENTOS " & XlcCadena
                    Case XlnCentenas = 3
                        XlcCadena = "TRESCIENTOS " & XlcCadena
                    Case XlnCentenas = 4
                        XlcCadena = "CUATROCIENTOS " & XlcCadena
                    Case XlnCentenas = 5
                        XlcCadena = "QUINIENTOS " & XlcCadena
                    Case XlnCentenas = 6
                        XlcCadena = "SEISCIENTOS " & XlcCadena
                    Case XlnCentenas = 7
                        XlcCadena = "SETECIENTOS " & XlcCadena
                    Case XlnCentenas = 8
                        XlcCadena = "OCHOCIENTOS " & XlcCadena
                    Case XlnCentenas = 9
                        XlcCadena = "NOVECIENTOS " & XlcCadena
                    Case Else
                        XlcCadena = XlcCadena
                End Select 'CENTENAS

                ' Analizo la terna
                Select Case True ' TERNA
                    Case XlnTerna = 1
                        XlcCadena = XlcCadena
                    Case XlnTerna = 2 And (XlnUnidades + XlnDecenas + XlnCentenas <> 0)
                        XlcCadena = XlcCadena & "MIL "
                    Case XlnTerna = 3 And (XlnUnidades + XlnDecenas + XlnCentenas <> 0) And XlnUnidades = 1 And XlnDecenas = 0 And XlnCentenas = 0
                        XlcCadena = XlcCadena & "MILLON "
                    Case XlnTerna = 3 And (XlnUnidades + XlnDecenas + XlnCentenas <> 0) And Not (XlnUnidades = 1 And XlnDecenas = 0 And XlnCentenas = 0)
                        XlcCadena = XlcCadena & "MILLONES "
                    Case XlnTerna = 4 And (XlnUnidades + XlnDecenas + XlnCentenas <> 0)
                        XlcCadena = XlcCadena & "MIL MILLONES "
                    Case XlnTerna = 5 And (XlnUnidades + XlnDecenas + XlnCentenas <> 0)
                        XlcCadena = XlcCadena & "BILLON "
                    Case XlnTerna = 6 And (XlnUnidades + XlnDecenas + XlnCentenas <> 0)
                        XlcCadena = XlcCadena & "BILLONES "
                    Case Else
                        XlcCadena = ""
                End Select 'TERNA

                'Armo el retorno terna a terna
                XlcRetorno = XlcCadena & XlcRetorno
                XlnTerna = XlnTerna + 1
            End While ' While

            If XlnTerna = 1 Then XlcRetorno = "CERO"

            Xresultado = XlcRetorno.ToString.TrimEnd.ToUpper & " " & XMoneda & " " & XlnFraccion.ToString.TrimStart & "/100 "
            '"MIL SETECIENTOS SESENTA 88/100 M.N."
            Return Xresultado
        End Function

        Private Function buildHeader(ByVal sboConsultaAddenda As Recordset, ByVal num As String) As String
            Dim sAddenda As New Text.StringBuilder
            Try
                sboConsultaAddenda.MoveFirst()
                'sboConsultaAddenda_01.Fields.Item("DocDate").Value.ToString.Trim
                sAddenda.Append("")
                sAddenda.Append("UNB+UNOA:1+" + sboConsultaAddenda.Fields.Item("EDIID").Value.ToString.Trim + ":ZZ+925485MX00:8+" + sboConsultaAddenda.Fields.Item("FechaCortaDocto").Value.ToString.Trim.Replace("-", "") + "+" + sboConsultaAddenda.Fields.Item("serie").Value.ToString.Trim + sboConsultaAddenda.Fields.Item("ifolio").Value.ToString.Trim + "'")
                sAddenda.Append("UNH+" + num + "+INVOIC:D:01B:UN:AMC002'")
                sAddenda.Append("BGM+380+" + sboConsultaAddenda.Fields.Item("ifolio").Value.ToString.Trim + "+9'") '# Folio
                sAddenda.Append("DTM+137:" + sboConsultaAddenda.Fields.Item("FechaLargaDocto").Value.ToString.Trim + ":102'") '# Fecha del Documento
                sAddenda.Append("FTX+ZZZ+++" + CantidadALetras(CDbl(sboConsultaAddenda.Fields.Item("MontoLetra").Value.ToString.Trim), "M.N.") + "+ES'") '# Monto en letra

                If sboConsultaAddenda.Fields.Item("OrType").Value.ToString.Trim = "ON" Then
                    sAddenda.Append("RFF+ON:" + sboConsultaAddenda.Fields.Item("NumAtCard").Value.ToString.Trim + "'") '# Referencia (pedidos / entregas)
                Else
                    sAddenda.Append("RFF+DQ:" + sboConsultaAddenda.Fields.Item("NumAtCard").Value.ToString.Trim + "'") '# Referencia (pedidos / entregas)
                End If

                sAddenda.Append("DTM+171:" + CDate(sboConsultaAddenda.Fields.Item("FechaEntrega").Value.ToString.Trim).ToString("yyyyMMdd") + ":102'") '# Fecha de Entrega
                If sboConsultaAddenda.Fields.Item("serie").Value.ToString.Trim.Length > 0 Then sAddenda.Append("RFF+BT:" + sboConsultaAddenda.Fields.Item("serie").Value.ToString.Trim + "'")
                'If sAut.Trim.Length > 0 Then sAddenda.Append("RFF+ATZ:" + sAut + "'")
            Catch ex As Exception

            End Try

            Return sAddenda.ToString
        End Function

        Private Function buildReciever(ByVal sboConsultaAddenda As Recordset) As String
            Dim sAddenda As New Text.StringBuilder
            Try
                sboConsultaAddenda.MoveFirst()
                sAddenda.Append("")
                sAddenda.Append("NAD+BY+" + sboConsultaAddenda.Fields.Item("GLNReceptor").Value.ToString.Trim) 'sRGlnCstmr
                sAddenda.Append("::9++" + sboConsultaAddenda.Fields.Item("Nombre").Value.ToString.Trim + "+") 'sRNombre
                sAddenda.Append(sboConsultaAddenda.Fields.Item("Calle").Value.ToString.Trim + " NO " & sboConsultaAddenda.Fields.Item("Nro").Value.ToString.Trim + ":") ' sRCalle  sRNumExt 
                sAddenda.Append(sboConsultaAddenda.Fields.Item("Colonia").Value.ToString.Trim + "+") 'sRColonia
                sAddenda.Append(sboConsultaAddenda.Fields.Item("Delegacion").Value.ToString.Trim + "+") 'sRDelegacion
                sAddenda.Append(sboConsultaAddenda.Fields.Item("Estado").Value.ToString.Trim + "+") 'sREstado
                sAddenda.Append(sboConsultaAddenda.Fields.Item("CP").Value.ToString.Trim + "'") 'sRCP
                sAddenda.Append("RFF+GN:" + sboConsultaAddenda.Fields.Item("RFC").Value.ToString.Trim + "'") 'sRRFC
            Catch ex As Exception

            End Try

            Return sAddenda.ToString
        End Function

        Private Function buildIssuing(ByVal sboConsultaAddenda As Recordset) As String
            Dim sAddenda As New Text.StringBuilder

            Try
                sboConsultaAddenda.MoveFirst()
                sAddenda.Append("")

                Dim GLN As String = ""

                If sboConsultaAddenda.Fields.Item("U_BXP_GLN1").Value.ToString.Trim.Length = 13 Then
                    GLN = sboConsultaAddenda.Fields.Item("U_BXP_GLN1").Value.ToString
                End If

                'sAddenda.Append("NAD+SU+" + GLN + "++" + sboConsultaAddenda.Fields.Item("CompnyName").Value.ToString.Trim + "+")   ' sEGLNProv     sECompnyName
                sAddenda.Append("NAD+SU+++" + sboConsultaAddenda.Fields.Item("CompnyName").Value.ToString.Trim + "+")   ' sEGLNProv     sECompnyName
                sAddenda.Append(sboConsultaAddenda.Fields.Item("Street").Value.ToString.Trim + ",")      'sEStreet
                sAddenda.Append(sboConsultaAddenda.Fields.Item("StreetNo").Value.ToString.Trim + ":")    'sEStreetNo
                sAddenda.Append(sboConsultaAddenda.Fields.Item("Block").Value.ToString.Trim + "+")       'sEBlock
                sAddenda.Append(sboConsultaAddenda.Fields.Item("County").Value.ToString.Trim + "+")      'sECounty
                sAddenda.Append(sboConsultaAddenda.Fields.Item("estado").Value.ToString.Trim + "+")      'sEestado
                sAddenda.Append(sboConsultaAddenda.Fields.Item("ZipCode").Value.ToString.Trim + "'")     'sEZipCode
                sAddenda.Append("RFF+GN:" + sboConsultaAddenda.Fields.Item("TaxIdNum").Value.ToString.Trim + "'")        'sETaxIdNum
                sAddenda.Append("RFF+IA:" + sboConsultaAddenda.Fields.Item("GLN").Value.ToString.Trim + "'")             'sEGLN
            Catch ex As Exception

            End Try

            Return sAddenda.ToString
        End Function

        Protected Function buildDelivery(ByVal sboConsultaAddenda As Recordset) As String
            Dim sAddenda As New Text.StringBuilder

            Try
                sboConsultaAddenda.MoveFirst()
                sAddenda.Append("")
                Dim sDMoneda As String = sboConsultaAddenda.Fields.Item("DocCur").Value.ToString.Trim
                If sDMoneda = "$" Or sDMoneda = "MXP" Then
                    sDMoneda = "MXN"
                End If

                sAddenda.Append("NAD+ST+")
                sAddenda.Append(sboConsultaAddenda.Fields.Item("U_BXP_GLNCOMER").Value.ToString.Trim + "::9++") '# EAN Destinatario       sDGLN
                sAddenda.Append(sboConsultaAddenda.Fields.Item("ADDRESS").Value.ToString.Trim + "+") '# Sucursal                   sDSuc
                sAddenda.Append(sboConsultaAddenda.Fields.Item("Street").Value.ToString.Trim + ":") '# Calle                    sDCalle
                sAddenda.Append(sboConsultaAddenda.Fields.Item("Block").Value.ToString.Trim + "+") '# Colonia                sDColonia
                sAddenda.Append(sboConsultaAddenda.Fields.Item("County").Value.ToString.Trim + "+") '# Delegacion         sDDelegacion
                sAddenda.Append(sboConsultaAddenda.Fields.Item("State").Value.ToString.Trim + "+") '# Estado                 sDEstado
                sAddenda.Append(sboConsultaAddenda.Fields.Item("ZipCode").Value.ToString.Trim + "'") '# Codigo Postal              sDCP
                sAddenda.Append("CUX+2:" + sDMoneda + ":4'") '# Moneda
                sAddenda.Append("PAT+1++5:3:D:" + sboConsultaAddenda.Fields.Item("GroupNum").Value.ToString.Trim + "'") '# Dias de Credito       sDExtraDays
            Catch ex As Exception

            End Try

            Return sAddenda.ToString
        End Function

        Private Function buildDetail(ByVal sboConsultaAddenda As Recordset) As String
            Dim sAddenda As New Text.StringBuilder
            Dim itmCounter As Integer
            Try
                sboConsultaAddenda.MoveFirst()
                sAddenda.Append("")
                Dim sSKU As String = ""
                Dim sDescripcion As String = ""
                Dim dCantidad As String = ""
                Dim dImporte As String = ""
                Dim dPrecio As String = ""
                Dim dImpuestoVat As String = ""
                Dim dMontoImpuestoVat As String = ""
                Dim dImpuestoGst As String = ""
                Dim dMontoImpuestoGst As String = ""


                'For iIndiceAddenda = 0 To sboConsultaAddenda_02.RecordCount - 1
                '    Level2.SetAttribute(attr.Name, sboConsultaAddenda_02.Fields.Item("VisOrder").Value.ToString.Trim)

                'Next

                Funciones.Genericas.MostrarMensaje("Generar Addenda - buildDetail", Variables.Globales.FormasMensajes.BarraEstado)

                sboConsultaAddenda.MoveFirst()

                For itmCounter = 0 To sboConsultaAddenda.RecordCount - 1


                    Funciones.Genericas.MostrarMensaje("Generar Addenda - For", Variables.Globales.FormasMensajes.BarraEstado)

                    sSKU = sboConsultaAddenda.Fields.Item("SKU").Value.ToString.Trim 'getFieldValue(dvItemsQuery1, itmCounter, "SKU", 0)
                    sDescripcion = sboConsultaAddenda.Fields.Item("Dscription").Value.ToString.Trim 'getFieldValue(dvItemsQuery1, itmCounter, "Dscription", 0)
                    dCantidad = Funciones.Genericas.ColocaDecimales_StrToStr(4, sboConsultaAddenda.Fields.Item("Quantity").Value.ToString.Trim, "") 'getFieldValue(dvItemsQuery1, itmCounter, "Quantity", 0)
                    dImporte = Funciones.Genericas.ColocaDecimales_StrToStr(4, sboConsultaAddenda.Fields.Item("LineTotal").Value.ToString.Trim, "") 'getFieldValue(dvItemsQuery1, itmCounter, "LineTotal", 0)
                    dPrecio = Funciones.Genericas.ColocaDecimales_StrToStr(4, sboConsultaAddenda.Fields.Item("Price").Value.ToString.Trim, "") 'getFieldValue(dvItemsQuery1, itmCounter, "Price", 0)
                    dImpuestoVat = Funciones.Genericas.ColocaDecimales_StrToStr(4, sboConsultaAddenda.Fields.Item("VatPrcnt").Value.ToString.Trim, "") 'getFieldValue(dvItemsQuery1, itmCounter, "VatPrcnt", 0)
                    dMontoImpuestoVat = Funciones.Genericas.ColocaDecimales_StrToStr(4, sboConsultaAddenda.Fields.Item("VatSum").Value.ToString.Trim, "") 'getFieldValue(dvItemsQuery1, itmCounter, "VatSum", 0)
                    dImpuestoGst = Funciones.Genericas.ColocaDecimales_StrToStr(4, sboConsultaAddenda.Fields.Item("GstPrcnt").Value.ToString.Trim, "") 'getFieldValue(dvItemsQuery1, itmCounter, "VatPrcnt", 0) 'GstPrcnt
                    dMontoImpuestoGst = Funciones.Genericas.ColocaDecimales_StrToStr(4, sboConsultaAddenda.Fields.Item("GstSum").Value.ToString.Trim, "") 'getFieldValue(dvItemsQuery1, itmCounter, "VatSum", 0) 'GstSum

                    Funciones.Genericas.MostrarMensaje("Generar Addenda - buildDetail - 1", Variables.Globales.FormasMensajes.BarraEstado)

                    sAddenda.Append("LIN+" + (itmCounter + 1).ToString + "++" + sSKU + ":SRV::9'") '# SKU
                    sAddenda.Append("PIA+1+" + sSKU + ":IN'") '# SKU
                    sAddenda.Append("IMD+F++:::" + sDescripcion & "::ES'") '# Descripcion
                    sAddenda.Append("QTY+47:" + dCantidad + ":EA'") '# Cantidad
                    sAddenda.Append("MOA+203:" + dImporte + "'") '# Importe
                    sAddenda.Append("PRI+AAA:" + dPrecio + "::::EA'") '# Precio Unitario
                    sAddenda.Append("TAX+7+VAT+++:::" + dImpuestoVat + "+B'") '# % IVA
                    sAddenda.Append("MOA+124:" + dMontoImpuestoVat + "'") '# Monto IVA
                    'ieps
                    If CDbl(dMontoImpuestoGst) > 0 Then
                        sAddenda.Append("TAX+7+GST+++:::" + dImpuestoGst + "'") '# % IVA
                        sAddenda.Append("MOA+124:" + dMontoImpuestoGst + "'") '# Monto IVA
                    End If

                    Funciones.Genericas.MostrarMensaje("Generar Addenda - buildDetail - 2", Variables.Globales.FormasMensajes.BarraEstado)

                    Funciones.Genericas.MostrarMensaje("sAddenda - " + sAddenda.ToString, Variables.Globales.FormasMensajes.BarraEstado)
                    sboConsultaAddenda.MoveNext()
                Next
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje("Generar Addenda - buildDetail Error - " + ex.Message, Variables.Globales.FormasMensajes.BarraEstado)
            End Try

            Return sAddenda.ToString
        End Function

        Private Function buildSummary(ByVal sboConsultaAddenda As Recordset) As String
            Dim sAddenda As New Text.StringBuilder

            Try
                sboConsultaAddenda.MoveFirst()
                sAddenda.Append("")
                sAddenda.Append("UNS+S'")
                sAddenda.Append("CNT+2:" + "1" + "'")
                sAddenda.Append("MOA+9:" + Funciones.Genericas.ColocaDecimales_StrToStr(4, sboConsultaAddenda.Fields.Item("DocTotal").Value.ToString.Trim, "") + "'") '# Total
                sAddenda.Append("MOA+79:" + Funciones.Genericas.ColocaDecimales_StrToStr(4, sboConsultaAddenda.Fields.Item("SubTotal").Value.ToString.Trim, "") + "'") '# SubTotal
                sAddenda.Append("MOA+125:" + Funciones.Genericas.ColocaDecimales_StrToStr(4, sboConsultaAddenda.Fields.Item("SubTotal").Value.ToString.Trim, "") + "'") '# SubTotal
                sAddenda.Append("TAX+7+VAT+++:::" + Funciones.Genericas.ColocaDecimales_StrToStr(4, sboConsultaAddenda.Fields.Item("VatPerc").Value.ToString.Trim, "") + "'") '# % IVA
                sAddenda.Append("MOA+124:" + Funciones.Genericas.ColocaDecimales_StrToStr(4, sboConsultaAddenda.Fields.Item("VatSum").Value.ToString.Trim, "") + "'") '# Monto IVA

                If CDbl(sboConsultaAddenda.Fields.Item("IEPSPerc").Value.ToString.Trim) > 0 Then
                    sAddenda.Append("TAX+7+GST+++:::" + Funciones.Genericas.ColocaDecimales_StrToStr(4, sboConsultaAddenda.Fields.Item("IEPSPerc").Value.ToString.Trim, "") + "'") '# % IEPS
                    sAddenda.Append("MOA+124:" + Funciones.Genericas.ColocaDecimales_StrToStr(4, sboConsultaAddenda.Fields.Item("IEPSSum").Value.ToString.Trim, "") + "'") '# Monto IEPS
                End If

                'If dRImpuestoGst_02 > 0 Then
                '    sAddenda.Append("TAX+7+GST+++:::" + Format(CDbl(sRImpuestoGstPC_02), decimalFormatMask) + "'") '# % IEPS
                '    sAddenda.Append("MOA+124:" + Format(dRImpuestoGst_02, decimalFormatMask) + "'") '# Monto IEPS

                'End If

            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje("Generar Addenda - buildSummary Error - " + ex.Message, Variables.Globales.FormasMensajes.BarraEstado)
            End Try

            Return sAddenda.ToString
        End Function

        Private Function EndSegment(ByVal num As String, ByVal iDcEntry As String, ByVal sSerie2 As String, ByVal iFolio As String) As String
            Dim sAddenda As New Text.StringBuilder
            Try
                sAddenda.Append("")
                sAddenda.Append("UNT+" + num + "+" + iDcEntry + "'") 'sRGlnCstmr
                sAddenda.Append("UNZ+1+" + sSerie2 + iFolio + "'") 'sRNombre
            Catch ex As Exception

            End Try

            Return sAddenda.ToString
        End Function

#End Region

#Region "Propiedades"
        Public Property DocEntryCFDI As Integer
            Get
                DocEntryCFDI = iDocEntryCFDI
            End Get
            Set(value As Integer)
                iDocEntryCFDI = value
            End Set
        End Property

        Public Property TipoDoc As TiposDoc
            Get
                TipoDoc = eTipoDoc
            End Get
            Set(value As TiposDoc)
                eTipoDoc = value
            End Set
        End Property

        Public Property DocEntryDoc As Integer
            Get
                DocEntryDoc = iDocEntryDocumento
            End Get
            Set(value As Integer)
                iDocEntryDocumento = value
            End Set
        End Property

        Public Property DocNumDoc As Integer
            Get
                DocNumDoc = iDocNumDocumento
            End Get
            Set(value As Integer)
                iDocNumDocumento = value
            End Set
        End Property

        Public Property PAC As String
            Get
                PAC = sPACTimbrado
            End Get
            Set(value As String)
                sPACTimbrado = value
            End Set
        End Property

        Public Property Modo As String
            Get
                Modo = sModoTimbrado
            End Get
            Set(value As String)
                sModoTimbrado = value
            End Set
        End Property

        Public ReadOnly Property GetCadenaMensaje As String
            Get
                GetCadenaMensaje = Variables.Globales.CadenaMensaje.ToString.Trim
            End Get
        End Property
#End Region


        Public Sub fSendMail(ByVal DocEntryDoc As String, ByVal sTipoDoc As String)
            Try

                Funciones.Genericas.MostrarMensaje("fSendMail DocEntryDoc " + DocEntryDoc, Variables.Globales.FormasMensajes.BarraEstado)

                Funciones.Genericas.MostrarMensaje("fSendMail 1 ", Variables.Globales.FormasMensajes.BarraEstado)

                Dim sQuery As SupportLayer.ST.ConsultaSQL

                Dim sboConsultaAddenda_01 As Recordset = Nothing
                Dim sboConsultaAddenda_02 As Recordset = Nothing
                Dim sboConsultaAddenda_03 As Recordset = Nothing

                Select Case Variables.Globales.DI_API.DbServerType
                    Case BoDataServerTypes.dst_HANADB
                        sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCorreoEnvio.sql")
                    Case Else
                        sQuery.Value = String.Empty   'Agregar consulta SQL
                End Select

                Funciones.Genericas.MostrarMensaje("fSendMail 2 ", Variables.Globales.FormasMensajes.BarraEstado)


                Funciones.Genericas.MostrarMensaje("fSendMail 3 " + DocEntryDoc.ToString, Variables.Globales.FormasMensajes.BarraEstado)


                sQuery.Value = sQuery.Value.Replace("@1", DocEntryDoc.ToString)
                sQuery.Value = sQuery.Value.Replace("@TO", sTipoDoc)

                Funciones.Genericas.MostrarMensaje("fSendMail 3 ", Variables.Globales.FormasMensajes.BarraEstado)

                Funciones.Genericas.MostrarMensaje("fSendMail sQuery 1 " + sQuery.Value, Variables.Globales.FormasMensajes.BarraEstado)

                sboConsultaAddenda_01 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                sboConsultaAddenda_01.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)
                sboConsultaAddenda_01.MoveFirst()

                Funciones.Genericas.MostrarMensaje("fSendMail 4 ", Variables.Globales.FormasMensajes.BarraEstado)

                'sboConsultaAddenda_01.Fields.Item("Email").Value.ToString.Trim
                Dim Email As String = sboConsultaAddenda_01.Fields.Item("Email").Value.ToString.Trim
                Dim U_BXP_INM_DETM As String = sboConsultaAddenda_01.Fields.Item("U_BXP_INM_DETM").Value.ToString.Trim
                Dim U_DocNum As String = sboConsultaAddenda_01.Fields.Item("DocNum").Value.ToString.Trim

                Funciones.Genericas.MostrarMensaje("fSendMail 5 ", Variables.Globales.FormasMensajes.BarraEstado)

                Select Case Variables.Globales.DI_API.DbServerType
                    Case BoDataServerTypes.dst_HANADB
                        sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCorreoEmisor.sql")
                    Case Else
                        sQuery.Value = String.Empty   'Agregar consulta SQL
                End Select

                sQuery.Value = sQuery.Value.Replace("@1", DocEntryDoc.ToString)

                Funciones.Genericas.MostrarMensaje("fSendMail sQuery 2 " + sQuery.Value, Variables.Globales.FormasMensajes.BarraEstado)

                Funciones.Genericas.MostrarMensaje("fSendMail 6 ", Variables.Globales.FormasMensajes.BarraEstado)

                sboConsultaAddenda_02 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                sboConsultaAddenda_02.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)
                sboConsultaAddenda_02.MoveFirst()

                Funciones.Genericas.MostrarMensaje("fSendMail 7 ", Variables.Globales.FormasMensajes.BarraEstado)

                Dim U_BXP_SMTPSERVER As String = sboConsultaAddenda_02.Fields.Item("U_BXP_SMTPSERVER").Value.ToString.Trim
                Dim U_BXP_SMTPPORT As String = sboConsultaAddenda_02.Fields.Item("U_BXP_SMTPPORT").Value.ToString.Trim
                Dim U_BXP_SSL As String = sboConsultaAddenda_02.Fields.Item("U_BXP_SSL").Value.ToString.Trim
                Dim U_BXP_EMAILFROM As String = sboConsultaAddenda_02.Fields.Item("U_BXP_EMAILFROM").Value.ToString.Trim
                Dim U_BXP_EMAILFROMPWD As String = sboConsultaAddenda_02.Fields.Item("U_BXP_EMAILFROMPWD").Value.ToString.Trim
                Dim U_BXP_SUBJECT As String = sboConsultaAddenda_02.Fields.Item("U_BXP_SUBJECT").Value.ToString.Trim & " " & U_DocNum
                Dim U_BXP_BODY As String = sboConsultaAddenda_02.Fields.Item("U_BXP_BODY").Value.ToString.Trim

                'Dim U_BXP_BODY As String = vbCrLf
                'U_BXP_BODY += "Referencia para pago con transferencia electrónica: " & U_DocNum & " " & vbCrLf
                'U_BXP_BODY += "Comprobante Fiscal Digital por Internet (CFDI) " & vbCrLf
                'U_BXP_BODY += "Estimado(a) Cliente " & vbCrLf
                'U_BXP_BODY += "Adjunto Comprobante Fiscal Digital pot Internet " & vbCrLf
                'U_BXP_BODY += "Cualquier asunto relacionado con este Comprobante, estamos a sus órdenes en el siguiente correo: " & vbCrLf
                'U_BXP_BODY += "cuentas_cobrar1@gpmass.com " & vbCrLf
                'U_BXP_BODY += "cuentas_cobrar2@gpmass.com " & vbCrLf
                'U_BXP_BODY += vbCrLf





                Funciones.Genericas.MostrarMensaje("fSendMail 8 ", Variables.Globales.FormasMensajes.BarraEstado)

                Select Case Variables.Globales.DI_API.DbServerType
                    Case BoDataServerTypes.dst_HANADB
                        sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCorreoArchivos.sql")
                    Case Else
                        sQuery.Value = String.Empty   'Agregar consulta SQL
                End Select

                Funciones.Genericas.MostrarMensaje("fSendMail 9 ", Variables.Globales.FormasMensajes.BarraEstado)

                sQuery.Value = sQuery.Value.Replace("@1", U_BXP_INM_DETM.ToString)

                Funciones.Genericas.MostrarMensaje("fSendMail sQuery 3 " + sQuery.Value, Variables.Globales.FormasMensajes.BarraEstado)

                Funciones.Genericas.MostrarMensaje("fSendMail 10 ", Variables.Globales.FormasMensajes.BarraEstado)

                sboConsultaAddenda_03 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                sboConsultaAddenda_03.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)
                sboConsultaAddenda_03.MoveFirst()

                Funciones.Genericas.MostrarMensaje("fSendMail 11 ", Variables.Globales.FormasMensajes.BarraEstado)

                Dim vFileXML As String = ""
                Dim vFilePDF As String = ""
                Dim vFileADD As String = ""

                Funciones.Genericas.MostrarMensaje("fSendMail 12 ", Variables.Globales.FormasMensajes.BarraEstado)

                For iIndiceAddenda = 0 To sboConsultaAddenda_03.RecordCount - 1
                    Dim U_BXP_INM_TIPO As String = sboConsultaAddenda_03.Fields.Item("U_BXP_INM_TIPO").Value.ToString.Trim
                    Dim U_BXP_INM_DIRE As String = sboConsultaAddenda_03.Fields.Item("U_BXP_INM_DIRE").Value.ToString.Trim
                    Dim U_BXP_INM_NOMB As String = sboConsultaAddenda_03.Fields.Item("U_BXP_INM_NOMB").Value.ToString.Trim


                    Funciones.Genericas.MostrarMensaje("fSendMail U_BXP_INM_TIPO " + U_BXP_INM_TIPO, Variables.Globales.FormasMensajes.BarraEstado)
                    If File.Exists(U_BXP_INM_DIRE) Then
                        If U_BXP_INM_TIPO = "XML" Then
                            vFileXML = U_BXP_INM_DIRE
                            Funciones.Genericas.MostrarMensaje("fSendMail Archivos XML " + U_BXP_INM_DIRE, Variables.Globales.FormasMensajes.BarraEstado)
                        ElseIf U_BXP_INM_TIPO = "PDF" Then
                            vFilePDF = U_BXP_INM_DIRE
                            Funciones.Genericas.MostrarMensaje("fSendMail Archivos PDF " + U_BXP_INM_DIRE, Variables.Globales.FormasMensajes.BarraEstado)
                        ElseIf U_BXP_INM_TIPO = "ADD" Then
                            vFileADD = U_BXP_INM_DIRE
                            Funciones.Genericas.MostrarMensaje("fSendMail Archivos ADD " + U_BXP_INM_DIRE, Variables.Globales.FormasMensajes.BarraEstado)
                        End If
                    End If

                    sboConsultaAddenda_03.MoveNext()
                Next

                Funciones.Genericas.MostrarMensaje("fSendMail 13 ", Variables.Globales.FormasMensajes.BarraEstado)

                Dim vSendMail As SendMail
                vSendMail = New SendMail(U_BXP_EMAILFROM, U_BXP_EMAILFROMPWD, U_BXP_SMTPSERVER, U_BXP_SMTPPORT, U_BXP_SSL)
                vSendMail.SendMail(Email, U_BXP_SUBJECT, U_BXP_BODY, vFileXML, vFilePDF, vFileADD)

                Funciones.Genericas.MostrarMensaje("fSendMail 14 ", Variables.Globales.FormasMensajes.BarraEstado)
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje("fSendMail Error " + ex.Message, Variables.Globales.FormasMensajes.BarraEstado)
                'Return False
            End Try

        End Sub


    End Class
End Namespace
