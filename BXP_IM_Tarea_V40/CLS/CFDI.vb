Imports System.IO
Imports SAPbobsCOM
Imports SAPbouiCOM
Imports System.Xml
Imports System.Text
Imports System.Reflection
Imports SupportSAP

Namespace BXP
    Public Class CFDI
#Region "Atributos"
        Private iDocEntryCFDI As Integer
        Private iDocEntryDocumento As Integer
        Private iDocNumDocumento As Integer
        Private sPACTimbrado As String
        Private sModoTimbrado As String
        Private eTipoDoc As TiposDoc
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

#End Region

#Region "Eventos"
        Public Function ItemEvent(ByRef oConexion As BXP.Principal, ByVal FormUID As String, ByRef pVal As ItemEvent, ByRef BubbleEvent As Boolean) As Boolean

            Dim sError As String = String.Empty

            Try
                If pVal.BeforeAction Then
                    Select Case pVal.EventType
                        Case BoEventTypes.et_ITEM_PRESSED
                            Select Case pVal.ItemUID
                                Case "btTimbrar"
                                    'Valida si esta en modo ok, de lo contrario no timbra, también si no esta ya timbrado el doc
                                    If Not ValidaMandarTimbrar(oConexion, FormUID, sError) Then
                                        BubbleEvent = False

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
                        Case BoEventTypes.et_CHOOSE_FROM_LIST
                            If Not ManejaChooseFormList(oConexion, FormUID, pVal, sError) Then
                                oConexion.MostrarMensaje(sError, BXP.Principal.FormasMensajes.BarraEstado, BoStatusBarMessageType.smt_Error)

                                Return False
                            End If
                        Case BoEventTypes.et_ITEM_PRESSED
                            Select Case pVal.ItemUID
                                Case "btTimbrar"
                                    If Not MandaTimbrar(oConexion, FormUID, sError) Then
                                        Return False
                                    End If
                                Case "btGenPDF"
                                    If Not RecuperarPDF(oConexion, FormUID, sError) Then
                                        oConexion.MostrarMensaje(sError, BXP.Principal.FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Error)

                                        Return False
                                    End If
                                Case "btGenXML"
                                    If Not MandaXML(oConexion, FormUID, sError) Then
                                        Return False
                                    End If
                                Case "btGenAde"
                                    If Not MandaAddenda(oConexion, FormUID, sError) Then
                                        Return False
                                    End If
                                Case "btGenVer"
                                    If Not MandaVerificar(oConexion, FormUID, sError) Then
                                        Return False
                                    End If
                                Case "btGenCan"
                                    If Not MandaCancelar(oConexion, FormUID, sError) Then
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

#Region "Métodos"
        Protected Friend Function AgregaRegistroCFDI(ByRef oConexion As BXP.Principal, ByVal bTimbrar As Boolean, ByVal bAbrirVentana As Boolean, ByRef sError As String) As Boolean

            Dim iIndice As Integer
            Dim sQuery As SupportLayer.ST.ConsultaSQL
            Dim sTablaOrigen As String
            Dim dFechaHora As DateTime
            Dim sboConsulta As Recordset = Nothing
            Dim sboServicioCmpn As CompanyService = Nothing
            Dim sboServicioGnrl As GeneralService = Nothing
            Dim sboData As GeneralData = Nothing
            Dim sboDataHijas As GeneralDataCollection = Nothing
            Dim sboDataHija As GeneralData = Nothing
            Dim sboParametrosGnrls As GeneralDataParams = Nothing
            Dim sboDoc As Documents = Nothing
            Dim sboPago As Payments = Nothing
            Dim sboTransfert As StockTransfer = Nothing
            'Dim sboSalida As SAPbobsCOM = Nothing
            Dim oTimbrado As BXP_TimbradoInvoiceManager.BXP.TimbrarCFDI

            Try
                oConexion.MostrarMensaje("Entro AgregaRegistroCFDI ", BXP.Principal.FormasMensajes.BarraEstado)

                'Obtenemos la tabla del documento origen
                Select Case eTipoDoc
                    Case TiposDoc.FD
                        sTablaOrigen = "INV"
                    Case TiposDoc.FA
                        sTablaOrigen = "DPI"
                    Case TiposDoc.NC
                        sTablaOrigen = "RIN"
                    Case TiposDoc.PG
                        sTablaOrigen = "RCT"
                    Case TiposDoc.TS
                        sTablaOrigen = "WTR"
                    Case TiposDoc.CP
                        sTablaOrigen = "DLN"
                    Case TiposDoc.SA
                        sTablaOrigen = "IGE"
                    Case Else
                        sError = "No se logro recuperar la tabla del documento origen"

                        Return False
                End Select

                oConexion.MostrarMensaje("Recuperando y guardando información...", Principal.FormasMensajes.BarraEstado)

                'Obtenemos el company service
                sboServicioCmpn = oConexion.Sbo_DI.GetCompanyService()

                oConexion.MostrarMensaje("AgregaRegistroCFDI 1", Principal.FormasMensajes.BarraEstado)

                'Obtenemos el UDO mediante el Code
                sboServicioGnrl = sboServicioCmpn.GetGeneralService("BXP_INM_CFDI_HEADER")

                oConexion.MostrarMensaje("AgregaRegistroCFDI 2", Principal.FormasMensajes.BarraEstado)

                'Inicializamos los campos
                sboData = sboServicioGnrl.GetDataInterface(GeneralServiceDataInterfaces.gsGeneralData)

                oConexion.MostrarMensaje("AgregaRegistroCFDI 3", Principal.FormasMensajes.BarraEstado)

                'Obtenemos los datos de encabezado
                Select Case eTipoDoc
                    Case TiposDoc.PG
                        sQuery = Funciones.Genericas.LeerQuery(oConexion, "BXP_ObtenerCarga_Pagos_Header.sql")
                    Case Else
                        sQuery = Funciones.Genericas.LeerQuery(oConexion, "BXP_ObtenerCarga_Header.sql")
                End Select

                sQuery.Value = sQuery.Value.Replace("@1", iDocEntryDocumento.ToString)
                sQuery.Value = sQuery.Value.Replace("@TO", sTablaOrigen)

                If ("@TO" = "IGE") Then
                    sQuery.Value = sQuery.Value.Replace("U_UsoCFDI", "")
                End If

                oConexion.MostrarMensaje("AgregaRegistroCFDI 4 - " + sQuery.Value, Principal.FormasMensajes.BarraEstado)

                oConexion.MostrarMensaje("AgregaRegistroCFDI 4", Principal.FormasMensajes.BarraEstado)

                sboConsulta = oConexion.Sbo_DI.GetBusinessObject(BoObjectTypes.BoRecordset)
                sboConsulta.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                oConexion.MostrarMensaje("AgregaRegistroCFDI 5", Principal.FormasMensajes.BarraEstado)

                If sboConsulta.RecordCount = 0 Then
                    sError = "No se logro recuperar los datos de encabezado, contacte a desarrollo"

                    Return False
                End If

                oConexion.MostrarMensaje("AgregaRegistroCFDI 6", Principal.FormasMensajes.BarraEstado)

                sboConsulta.MoveFirst()

                'Agregamos los campos de encabezado
                sModoTimbrado = sboConsulta.Fields.Item("Modo").Value.ToString

                oConexion.MostrarMensaje("AgregaRegistroCFDI 6 - 1 - 1", Principal.FormasMensajes.BarraEstado)

                sboData.SetProperty("U_BXP_INM_MODO", sModoTimbrado)

                oConexion.MostrarMensaje("AgregaRegistroCFDI 6 - 1 - 2", Principal.FormasMensajes.BarraEstado)

                sboData.SetProperty("U_BXP_INM_TDOR", sboConsulta.Fields.Item("TipoDocOrigen").Value.ToString)

                oConexion.MostrarMensaje("AgregaRegistroCFDI 6 - 1 - 3", Principal.FormasMensajes.BarraEstado)

                sboData.SetProperty("U_BXP_INM_DEOR", sboConsulta.Fields.Item("DocEntryOrigen").Value.ToString)

                oConexion.MostrarMensaje("AgregaRegistroCFDI 6 - 1 - 4", Principal.FormasMensajes.BarraEstado)

                sPACTimbrado = sboConsulta.Fields.Item("PACTimbrado").Value.ToString

                oConexion.MostrarMensaje("AgregaRegistroCFDI 6 - 1 - 5", Principal.FormasMensajes.BarraEstado)

                sboData.SetProperty("U_BXP_INM_PACT", sPACTimbrado)

                oConexion.MostrarMensaje("AgregaRegistroCFDI 6 - 1 - 6", Principal.FormasMensajes.BarraEstado)

                sboData.SetProperty("U_BXP_INM_TCOM", sboConsulta.Fields.Item("TieneComplementos").Value.ToString)

                oConexion.MostrarMensaje("AgregaRegistroCFDI 6 - 1 - 7", Principal.FormasMensajes.BarraEstado)

                sboData.SetProperty("U_BXP_INM_TADN", sboConsulta.Fields.Item("TieneAdendas").Value.ToString)

                oConexion.MostrarMensaje("AgregaRegistroCFDI 6 - 1 - 8", Principal.FormasMensajes.BarraEstado)

                sboData.SetProperty("U_BXP_INM_EDOC", sboConsulta.Fields.Item("EstadoTimbrado").Value.ToString)

                oConexion.MostrarMensaje("AgregaRegistroCFDI 6 - 1 - 9", Principal.FormasMensajes.BarraEstado)

                sboData.SetProperty("U_BXP_INM_VERS", Variables.Globales.VersionCFDI)

                oConexion.MostrarMensaje("AgregaRegistroCFDI 6 - 1 - 10", Principal.FormasMensajes.BarraEstado)

                sboData.SetProperty("U_BXP_INM_SERD", sboConsulta.Fields.Item("Serie").Value.ToString)

                oConexion.MostrarMensaje("AgregaRegistroCFDI 6 - 1 - 11", Principal.FormasMensajes.BarraEstado)

                sboData.SetProperty("U_BXP_INM_FOLD", sboConsulta.Fields.Item("Folio").Value.ToString)

                oConexion.MostrarMensaje("AgregaRegistroCFDI 6 - 1 - 12", Principal.FormasMensajes.BarraEstado)

                sboData.SetProperty("U_BXP_INM_FECH", sboConsulta.Fields.Item("FechaEmision").Value.ToString)

                oConexion.MostrarMensaje("AgregaRegistroCFDI 6 - 1 - 13", Principal.FormasMensajes.BarraEstado)

                oConexion.MostrarMensaje("AgregaRegistroCFDI 6 - 2", Principal.FormasMensajes.BarraEstado)

                dFechaHora = DateTime.Now
                sboData.SetProperty("U_BXP_INM_HORA", dFechaHora)

                sboData.SetProperty("U_BXP_INM_CFMP", sboConsulta.Fields.Item("CodFormaPago").Value.ToString)
                sboData.SetProperty("U_BXP_INM_DFMP", sboConsulta.Fields.Item("DesFormaPago").Value.ToString)
                sboData.SetProperty("U_BXP_INM_CONP", sboConsulta.Fields.Item("CondicionesDePago").Value.ToString)
                sboData.SetProperty("U_BXP_INM_SUBT", CDbl(sboConsulta.Fields.Item("SubTotal").Value.ToString))
                sboData.SetProperty("U_BXP_INM_DESC", CDbl(sboConsulta.Fields.Item("Descuento").Value.ToString))
                sboData.SetProperty("U_BXP_INM_MNDA", sboConsulta.Fields.Item("Moneda").Value.ToString)
                sboData.SetProperty("U_BXP_INM_TPCM", CDbl(sboConsulta.Fields.Item("TipoCambio").Value.ToString))
                sboData.SetProperty("U_BXP_INM_TOTL", CDbl(sboConsulta.Fields.Item("Total").Value.ToString))
                sboData.SetProperty("U_BXP_INM_TPCP", sboConsulta.Fields.Item("TipoDeComprobante").Value.ToString)
                sboData.SetProperty("U_BXP_INM_CEXP", sboConsulta.Fields.Item("CodExportacion").Value.ToString)
                sboData.SetProperty("U_BXP_INM_DEXP", sboConsulta.Fields.Item("DesExportacion").Value.ToString)
                sboData.SetProperty("U_BXP_INM_CMTP", sboConsulta.Fields.Item("CodMetodoPago").Value.ToString)
                sboData.SetProperty("U_BXP_INM_DMTP", sboConsulta.Fields.Item("DesMetodoPago").Value.ToString)
                sboData.SetProperty("U_BXP_INM_LGEX", sboConsulta.Fields.Item("LugarExpedicion").Value.ToString)
                sboData.SetProperty("U_BXP_INM_CONF", sboConsulta.Fields.Item("CodigoConfirmacionPAC").Value.ToString)
                sboData.SetProperty("U_BXP_INM_CPRD", sboConsulta.Fields.Item("CodPeriodicidad").Value.ToString)
                sboData.SetProperty("U_BXP_INM_DPRD", sboConsulta.Fields.Item("DesPeriodicidad").Value.ToString)
                sboData.SetProperty("U_BXP_INM_CMES", sboConsulta.Fields.Item("CodMeses").Value.ToString)
                sboData.SetProperty("U_BXP_INM_DMES", sboConsulta.Fields.Item("DesMeses").Value.ToString)

                oConexion.MostrarMensaje("AgregaRegistroCFDI 6 - 3", Principal.FormasMensajes.BarraEstado)

                If sboConsulta.Fields.Item("CodPeriodicidad").Value.ToString <> String.Empty Then
                    sboData.SetProperty("U_BXP_INM_ANIO", DateTime.Now.Year.ToString)
                Else
                    sboData.SetProperty("U_BXP_INM_ANIO", String.Empty)
                End If

                oConexion.MostrarMensaje("AgregaRegistroCFDI 6 - 4", Principal.FormasMensajes.BarraEstado)

                sboData.SetProperty("U_BXP_INM_RFCE", sboConsulta.Fields.Item("RFCEmisor").Value.ToString)
                sboData.SetProperty("U_BXP_INM_NOME", sboConsulta.Fields.Item("RazonSocialEmisor").Value.ToString)
                sboData.SetProperty("U_BXP_INM_CRFE", sboConsulta.Fields.Item("CodRegimenFiscalEmisor").Value.ToString)
                sboData.SetProperty("U_BXP_INM_DRFE", sboConsulta.Fields.Item("DesRegimenFiscalEmisor").Value.ToString)
                sboData.SetProperty("U_BXP_INM_FAAD", sboConsulta.Fields.Item("PCECFDIoPCGCFDISP").Value.ToString)
                sboData.SetProperty("U_BXP_INM_RFCR", sboConsulta.Fields.Item("RFCReceptor").Value.ToString)
                sboData.SetProperty("U_BXP_INM_NOMR", sboConsulta.Fields.Item("RazonSocialReceptor").Value.ToString)
                sboData.SetProperty("U_BXP_INM_DOFR", sboConsulta.Fields.Item("DomicilioFiscalReceptor").Value.ToString)
                sboData.SetProperty("U_BXP_INM_CPSR", sboConsulta.Fields.Item("CodPais").Value.ToString)
                sboData.SetProperty("U_BXP_INM_DPSR", sboConsulta.Fields.Item("DesPais").Value.ToString)
                sboData.SetProperty("U_BXP_INM_NRIR", sboConsulta.Fields.Item("NumRegIdTributReceptor").Value.ToString)
                sboData.SetProperty("U_BXP_INM_CRFR", sboConsulta.Fields.Item("CodRegimenFiscalReceptor").Value.ToString)
                sboData.SetProperty("U_BXP_INM_DRFR", sboConsulta.Fields.Item("DesRegimenFiscalReceptor").Value.ToString)
                sboData.SetProperty("U_BXP_INM_CUSO", sboConsulta.Fields.Item("CodUsoCFDI").Value.ToString)
                sboData.SetProperty("U_BXP_INM_DUSO", sboConsulta.Fields.Item("DesUsoCFDI").Value.ToString)

                oConexion.MostrarMensaje("AgregaRegistroCFDI 6 - 5", Principal.FormasMensajes.BarraEstado)

                sboData.SetProperty("U_BXP_INM_VERP", sboConsulta.Fields.Item("PG_VersionComplementoPago").Value.ToString)
                sboData.SetProperty("U_BXP_INM_RIVA", CDbl(sboConsulta.Fields.Item("PG_TotalRetencionesIVA").Value.ToString))
                sboData.SetProperty("U_BXP_INM_RISR", CDbl(sboConsulta.Fields.Item("PG_TotalRetencionesISR").Value.ToString))
                sboData.SetProperty("U_BXP_INM_RIEP", CDbl(sboConsulta.Fields.Item("PG_TotalRetencionesIEPS").Value.ToString))
                sboData.SetProperty("U_BXP_INM_TBA6", CDbl(sboConsulta.Fields.Item("PG_TotalTrasladosBaseIVA16").Value.ToString))
                sboData.SetProperty("U_BXP_INM_TIA6", CDbl(sboConsulta.Fields.Item("PG_TotalTrasladosImpuestoIVA16").Value.ToString))
                sboData.SetProperty("U_BXP_INM_TBA8", CDbl(sboConsulta.Fields.Item("PG_TotalTrasladosBaseIVA8").Value.ToString))
                sboData.SetProperty("U_BXP_INM_TIA8", CDbl(sboConsulta.Fields.Item("PG_TotalTrasladosImpuestoIVA8").Value.ToString))
                sboData.SetProperty("U_BXP_INM_TBA0", CDbl(sboConsulta.Fields.Item("PG_TotalTrasladosBaseIVA0").Value.ToString))
                sboData.SetProperty("U_BXP_INM_TIA0", CDbl(sboConsulta.Fields.Item("PG_TotalTrasladosImpuestoIVA0").Value.ToString))
                sboData.SetProperty("U_BXP_INM_TBAE", CDbl(sboConsulta.Fields.Item("PG_TotalTrasladosBaseIVAExento").Value.ToString))
                sboData.SetProperty("U_BXP_INM_MOTP", CDbl(sboConsulta.Fields.Item("MontoTotalPagos").Value.ToString))

                oConexion.MostrarMensaje("AgregaRegistroCFDI 6 - 6", Principal.FormasMensajes.BarraEstado)

                oConexion.MostrarMensaje("AgregaRegistroCFDI 7", Principal.FormasMensajes.BarraEstado)

                'Obtenemos los datos de conceptos
                Select Case eTipoDoc
                    Case TiposDoc.PG
                        sQuery = Funciones.Genericas.LeerQuery(oConexion, "BXP_ObtenerCarga_Pagos_Conceptos.sql")
                    Case Else
                        sQuery = Funciones.Genericas.LeerQuery(oConexion, "BXP_ObtenerCarga_Conceptos.sql")
                End Select

                oConexion.MostrarMensaje("AgregaRegistroCFDI 8", Principal.FormasMensajes.BarraEstado)

                sQuery.Value = sQuery.Value.Replace("@1", iDocEntryDocumento.ToString)
                sQuery.Value = sQuery.Value.Replace("@TO", sTablaOrigen)

                sboConsulta = oConexion.Sbo_DI.GetBusinessObject(BoObjectTypes.BoRecordset)
                sboConsulta.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                oConexion.MostrarMensaje("AgregaRegistroCFDI 9", Principal.FormasMensajes.BarraEstado)

                If sboConsulta.RecordCount = 0 Then
                    sError = "No se logro recuperar los datos de conceptos, contacte a desarrollo"

                    Return False
                End If

                sboConsulta.MoveFirst()

                'Agregamos datos de conceptos
                sboDataHijas = sboData.Child("BXP_INM_CFDI_CONCPT")

                oConexion.MostrarMensaje("AgregaRegistroCFDI 10", Principal.FormasMensajes.BarraEstado)

                For iIndice = 0 To sboConsulta.RecordCount - 1
                    sboDataHija = sboDataHijas.Add()

                    sboDataHija.SetProperty("U_BXP_INM_CTIP", sboConsulta.Fields.Item("TipoPoS").Value.ToString)
                    sboDataHija.SetProperty("U_BXP_INM_CDVS", sboConsulta.Fields.Item("DivisionPoS").Value.ToString)
                    sboDataHija.SetProperty("U_BXP_INM_CGRP", sboConsulta.Fields.Item("GrupoPoS").Value.ToString)
                    sboDataHija.SetProperty("U_BXP_INM_CCLS", sboConsulta.Fields.Item("ClasePoS").Value.ToString)
                    sboDataHija.SetProperty("U_BXP_INM_CPOS", sboConsulta.Fields.Item("ClavePoS").Value.ToString)
                    sboDataHija.SetProperty("U_BXP_INM_NART", sboConsulta.Fields.Item("NoIdentificacion").Value.ToString)
                    sboDataHija.SetProperty("U_BXP_INM_CANT", CDbl(sboConsulta.Fields.Item("Cantidad").Value.ToString))
                    sboDataHija.SetProperty("U_BXP_INM_CUND", sboConsulta.Fields.Item("CodUnidad").Value.ToString)
                    sboDataHija.SetProperty("U_BXP_INM_DUND", sboConsulta.Fields.Item("DesUnidad").Value.ToString)
                    sboDataHija.SetProperty("U_BXP_INM_DESC", sboConsulta.Fields.Item("Descripcion").Value.ToString)
                    sboDataHija.SetProperty("U_BXP_INM_VALU", CDbl(sboConsulta.Fields.Item("PrecioUnitario").Value.ToString))
                    sboDataHija.SetProperty("U_BXP_INM_IMPT", CDbl(sboConsulta.Fields.Item("ImporteAntesDescuento").Value.ToString))
                    sboDataHija.SetProperty("U_BXP_INM_IDES", CDbl(sboConsulta.Fields.Item("Descuento").Value.ToString))
                    sboDataHija.SetProperty("U_BXP_INM_OBJI", sboConsulta.Fields.Item("ObjImpuesto").Value.ToString)

                    sboDataHija.SetProperty("U_BXP_INM_LNCN", CInt(sboConsulta.Fields.Item("Linea").Value.ToString) + 1)
                    'sboDataHija.SetProperty("U_BXP_INM_CUPR", sboConsulta.Fields.Item("U_BXP_INM_CUPR").Value.ToString)

                    sboConsulta.MoveNext()
                Next

                oConexion.MostrarMensaje("AgregaRegistroCFDI 11", Principal.FormasMensajes.BarraEstado)

                If eTipoDoc <> TiposDoc.PG Then
                    'Obtenemos los datos de impuestos
                    sQuery = Funciones.Genericas.LeerQuery(oConexion, "BXP_ObtenerCarga_Impuestos.sql")

                    sQuery.Value = sQuery.Value.Replace("@1", iDocEntryDocumento.ToString)
                    sQuery.Value = sQuery.Value.Replace("@TO", sTablaOrigen)

                    sboConsulta = oConexion.Sbo_DI.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsulta.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    sboConsulta.MoveFirst()

                    'Agregamos datos de impuestos
                    sboDataHijas = sboData.Child("BXP_INM_CFDI_IMPSTS")

                    For iIndice = 0 To sboConsulta.RecordCount - 1
                        sboDataHija = sboDataHijas.Add()

                        sboDataHija.SetProperty("U_BXP_INM_LNCN", CInt(sboConsulta.Fields.Item("LineaConcepto").Value.ToString) + 1)
                        sboDataHija.SetProperty("U_BXP_INM_NART", sboConsulta.Fields.Item("NoIdentificacion").Value.ToString)
                        sboDataHija.SetProperty("U_BXP_INM_TIMP", sboConsulta.Fields.Item("TipoImpuesto").Value.ToString)
                        sboDataHija.SetProperty("U_BXP_INM_BASE", CDbl(sboConsulta.Fields.Item("Base").Value.ToString))
                        sboDataHija.SetProperty("U_BXP_INM_CIMP", sboConsulta.Fields.Item("CodImpuesto").Value.ToString)
                        sboDataHija.SetProperty("U_BXP_INM_DIMP", sboConsulta.Fields.Item("DesImpuesto").Value.ToString)
                        sboDataHija.SetProperty("U_BXP_INM_TFAC", sboConsulta.Fields.Item("TipoFactor").Value.ToString)
                        sboDataHija.SetProperty("U_BXP_INM_TSCT", CDbl(sboConsulta.Fields.Item("TasaCuota").Value.ToString))
                        sboDataHija.SetProperty("U_BXP_INM_IMPT", CDbl(sboConsulta.Fields.Item("Importe").Value.ToString))

                        sboConsulta.MoveNext()
                    Next

                    'Agregamos datos de información de terceros
                    'sboDataHijas = sboData.Child("BXP_INM_CFDI_TERCRS")

                    For iIndice = 0 To -1
                        sboDataHija = sboDataHijas.Add()

                        sboDataHija.SetProperty("", "")
                    Next

                    'Agregamos datos de información de aduana y número de predial
                    'sboDataHijas = sboData.Child("BXP_INM_CFDI_ADNPRD")

                    For iIndice = 0 To -1
                        sboDataHija = sboDataHijas.Add()

                        sboDataHija.SetProperty("", "")
                    Next

                    oConexion.MostrarMensaje("AgregaRegistroCFDI 11 - 2", Principal.FormasMensajes.BarraEstado)

                    'Obtenemos los datos de parte
                    sQuery = Funciones.Genericas.LeerQuery(oConexion, "BXP_ObtenerCarga_Parte.sql")

                    sQuery.Value = sQuery.Value.Replace("@1", iDocEntryDocumento.ToString)
                    sQuery.Value = sQuery.Value.Replace("@TO", sTablaOrigen)

                    sboConsulta = oConexion.Sbo_DI.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsulta.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    sboConsulta.MoveFirst()

                    'Agregamos información de parte
                    sboDataHijas = sboData.Child("BXP_INM_CFDI_PARTE")

                    For iIndice = 0 To sboConsulta.RecordCount - 1
                        sboDataHija = sboDataHijas.Add()

                        sboDataHija.SetProperty("U_BXP_INM_LNCN", CInt(sboConsulta.Fields.Item("LineaConcepto").Value.ToString) + 1)
                        sboDataHija.SetProperty("U_BXP_INM_CPOS", sboConsulta.Fields.Item("CodigoPoS").Value.ToString)
                        sboDataHija.SetProperty("U_BXP_INM_NART", sboConsulta.Fields.Item("ParteSerieLote").Value.ToString)
                        sboDataHija.SetProperty("U_BXP_INM_CANT", CDbl(sboConsulta.Fields.Item("Cantidad").Value.ToString))
                        sboDataHija.SetProperty("U_BXP_INM_CUND", sboConsulta.Fields.Item("CodUnidad").Value.ToString)
                        sboDataHija.SetProperty("U_BXP_INM_DUND", sboConsulta.Fields.Item("DesUnidad").Value.ToString)
                        sboDataHija.SetProperty("U_BXP_INM_DESC", sboConsulta.Fields.Item("Descripcion").Value.ToString)
                        sboDataHija.SetProperty("U_BXP_INM_VALU", CDbl(sboConsulta.Fields.Item("PrecioUnitario").Value.ToString))
                        sboDataHija.SetProperty("U_BXP_INM_IMPT", CDbl(sboConsulta.Fields.Item("Importe").Value.ToString))

                        'Modificacion 2023 11 06

                        sboDataHija.SetProperty("U_BXP_INM_FECH", sboConsulta.Fields.Item("FechaAdmi").Value.ToString)

                        sboDataHija.SetProperty("U_BXP_INM_ADUA", sboConsulta.Fields.Item("ADUANA").Value.ToString)
                        sboDataHija.SetProperty("U_BXP_INM_IMPO", sboConsulta.Fields.Item("IMPO").Value.ToString)

                        sboConsulta.MoveNext()
                    Next

                    'Agregamos información aduanera de las partes
                    'sboDataHijas = sboData.Child("BXP_INM_CFDI_PARTEA")

                    For iIndice = 0 To -1
                        sboDataHija = sboDataHijas.Add()

                        sboDataHija.SetProperty("", "")
                    Next

                    oConexion.MostrarMensaje("AgregaRegistroCFDI 11 - 3", Principal.FormasMensajes.BarraEstado)

                    'sQuery = Funciones.Genericas.LeerQuery(oConexion, "BXP_ObtenerCarga_ParteA.sql")

                    'sQuery.Value = sQuery.Value.Replace("@1", iDocEntryDocumento.ToString)
                    'sQuery.Value = sQuery.Value.Replace("@TO", sTablaOrigen)

                    'sboConsulta = oConexion.Sbo_DI.GetBusinessObject(BoObjectTypes.BoRecordset)
                    'sboConsulta.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    'sboConsulta.MoveFirst()

                    ''Agregamos información de parte
                    'sboDataHijas = sboData.Child("BXP_INM_CFDI_PARTEA")

                    'For iIndice = 0 To sboConsulta.RecordCount - 1
                    '    sboDataHija = sboDataHijas.Add()

                    '    sboDataHija.SetProperty("U_BXP_INM_LNPT", CInt(sboConsulta.Fields.Item("LineNum").Value.ToString) + 1)
                    '    sboDataHija.SetProperty("U_BXP_INM_NUMI", sboConsulta.Fields.Item("ADUANA").Value.ToString)

                    '    sboConsulta.MoveNext()
                    'Next

                    'Agregamos información aduanera de las partes
                    'sboDataHijas = sboData.Child("BXP_INM_CFDI_PARTEA")

                    'For iIndice = 0 To -1
                    '    sboDataHija = sboDataHijas.Add()

                    '    sboDataHija.SetProperty("", "")
                    'Next

                    'Obtenemos los datos de documentos relacionados
                    sQuery = Funciones.Genericas.LeerQuery(oConexion, "BXP_ObtenerCarga_Relacionados.sql")

                    sQuery.Value = sQuery.Value.Replace("@1", iDocEntryDocumento.ToString)
                    sQuery.Value = sQuery.Value.Replace("@TO", sTablaOrigen)

                    If oConexion.Sbo_DI.Version < 930000 Then
                        sQuery.Value = sQuery.Value.Replace("REL.""LinkRefTyp""", "REL.""U_LinkRefTyp""")
                    End If

                    sboConsulta = oConexion.Sbo_DI.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsulta.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    sboConsulta.MoveFirst()



                    'Agregamos información de documentos relacionados
                    If sboConsulta.RecordCount = 0 Then
                        sboData.SetProperty("U_BXP_INM_TREL", "No")
                    Else
                        sboData.SetProperty("U_BXP_INM_TREL", "Si")
                    End If

                    sboDataHijas = sboData.Child("BXP_INM_CFDI_RELCND")

                    For iIndice = 0 To sboConsulta.RecordCount - 1
                        If sboConsulta.Fields.Item("UUID").Value.ToString <> String.Empty Then

                            If Not String.IsNullOrEmpty(sboConsulta.Fields.Item("TIPO").Value.ToString) Then
                                sboDataHija = sboDataHijas.Add()

                                sboDataHija.SetProperty("U_BXP_INM_CREL", sboConsulta.Fields.Item("RELACION").Value.ToString)
                                sboDataHija.SetProperty("U_BXP_INM_DREL", sboConsulta.Fields.Item("DESCRIPCION").Value.ToString)
                                sboDataHija.SetProperty("U_BXP_INM_UUID", sboConsulta.Fields.Item("UUID").Value.ToString)
                                sboDataHija.SetProperty("U_BXP_INM_TIDO", sboConsulta.Fields.Item("TIPO").Value.ToString)
                                sboDataHija.SetProperty("U_BXP_INM_DEDO", sboConsulta.Fields.Item("ENTRY").Value.ToString)
                            End If

                        End If

                        sboConsulta.MoveNext()
                    Next
                End If

                oConexion.MostrarMensaje("AgregaRegistroCFDI 12", Principal.FormasMensajes.BarraEstado)

                If eTipoDoc = TiposDoc.PG Then
                    'Obtenemos los datos del pago
                    sQuery = Funciones.Genericas.LeerQuery(oConexion, "BXP_ObtenerCarga_Pagos_DatosTransf.sql")

                    sQuery.Value = sQuery.Value.Replace("@1", iDocEntryDocumento.ToString)
                    sQuery.Value = sQuery.Value.Replace("@TO", sTablaOrigen)

                    sboConsulta = oConexion.Sbo_DI.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsulta.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    sboConsulta.MoveFirst()

                    oConexion.MostrarMensaje("BXP_INM_PAGS_HEADER 1...", Principal.FormasMensajes.BarraEstado)

                    'Agregamos información del pago
                    sboDataHijas = sboData.Child("BXP_INM_PAGS_HEADER")

                    oConexion.MostrarMensaje("BXP_INM_PAGS_HEADER 2...", Principal.FormasMensajes.BarraEstado)

                    For iIndice = 0 To sboConsulta.RecordCount - 1
                        sboDataHija = sboDataHijas.Add()

                        oConexion.MostrarMensaje("BXP_INM_PAGS_HEADER 2...", Principal.FormasMensajes.BarraEstado)

                        sboDataHija.SetProperty("U_BXP_INM_FCHP", sboConsulta.Fields.Item("FechaPago").Value.ToString)

                        oConexion.MostrarMensaje("BXP_INM_PAGS_HEADER 2 - 1...", Principal.FormasMensajes.BarraEstado)

                        sboDataHija.SetProperty("U_BXP_INM_FOPA", sboConsulta.Fields.Item("FormaDePagoP").Value.ToString)

                        oConexion.MostrarMensaje("BXP_INM_PAGS_HEADER 2 - 2...", Principal.FormasMensajes.BarraEstado)

                        sboDataHija.SetProperty("U_BXP_INM_MDAP", sboConsulta.Fields.Item("MonedaP").Value.ToString)

                        oConexion.MostrarMensaje("BXP_INM_PAGS_HEADER 2 - 3...", Principal.FormasMensajes.BarraEstado)

                        sboDataHija.SetProperty("U_BXP_INM_TICP", CDbl(sboConsulta.Fields.Item("TipoCambioP").Value.ToString))

                        oConexion.MostrarMensaje("BXP_INM_PAGS_HEADER 2 - 4...", Principal.FormasMensajes.BarraEstado)

                        sboDataHija.SetProperty("U_BXP_INM_MTOP", CDbl(sboConsulta.Fields.Item("Monto").Value.ToString))

                        oConexion.MostrarMensaje("BXP_INM_PAGS_HEADER 2 - 5...", Principal.FormasMensajes.BarraEstado)

                        sboDataHija.SetProperty("U_BXP_INM_NUMO", sboConsulta.Fields.Item("NumOperacion").Value.ToString)

                        oConexion.MostrarMensaje("BXP_INM_PAGS_HEADER 2 - 6...", Principal.FormasMensajes.BarraEstado)

                        sboDataHija.SetProperty("U_BXP_INM_RFCO", sboConsulta.Fields.Item("RfcEmisorCtaOrd").Value.ToString)

                        oConexion.MostrarMensaje("BXP_INM_PAGS_HEADER 2 - 7...", Principal.FormasMensajes.BarraEstado)

                        sboDataHija.SetProperty("U_BXP_INM_NBOE", sboConsulta.Fields.Item("NomBancoOrdExt").Value.ToString)

                        oConexion.MostrarMensaje("BXP_INM_PAGS_HEADER 2 - 8...", Principal.FormasMensajes.BarraEstado)

                        sboDataHija.SetProperty("U_BXP_INM_CUOR", sboConsulta.Fields.Item("CtaOrdenante").Value.ToString)

                        oConexion.MostrarMensaje("BXP_INM_PAGS_HEADER 2 - 9...", Principal.FormasMensajes.BarraEstado)

                        sboDataHija.SetProperty("U_BXP_INM_RFCB", sboConsulta.Fields.Item("RfcEmisorCtaBen").Value.ToString)

                        oConexion.MostrarMensaje("BXP_INM_PAGS_HEADER 2 - 10...", Principal.FormasMensajes.BarraEstado)

                        sboDataHija.SetProperty("U_BXP_INM_CUBE", sboConsulta.Fields.Item("CtaBeneficiario").Value.ToString)

                        oConexion.MostrarMensaje("BXP_INM_PAGS_HEADER 2 - 11...", Principal.FormasMensajes.BarraEstado)

                        sboDataHija.SetProperty("U_BXP_INM_TCPG", String.Empty)

                        oConexion.MostrarMensaje("BXP_INM_PAGS_HEADER 2 - 12...", Principal.FormasMensajes.BarraEstado)

                        sboDataHija.SetProperty("U_BXP_INM_CERP", String.Empty)

                        oConexion.MostrarMensaje("BXP_INM_PAGS_HEADER 2 - 13...", Principal.FormasMensajes.BarraEstado)

                        sboDataHija.SetProperty("U_BXP_INM_CADP", String.Empty)

                        oConexion.MostrarMensaje("BXP_INM_PAGS_HEADER 2 - 14...", Principal.FormasMensajes.BarraEstado)

                        sboDataHija.SetProperty("U_BXP_INM_SLLP", String.Empty)

                        oConexion.MostrarMensaje("BXP_INM_PAGS_HEADER 2 - 15...", Principal.FormasMensajes.BarraEstado)

                        sboConsulta.MoveNext()
                    Next

                    oConexion.MostrarMensaje("BXP_INM_PAGS_HEADER 3...", Principal.FormasMensajes.BarraEstado)

                    'Obtenemos los datos de impuestos del pago
                    sQuery = Funciones.Genericas.LeerQuery(oConexion, "BXP_ObtenerCarga_Pagos_Impuestos.sql")

                    sQuery.Value = sQuery.Value.Replace("@1", iDocEntryDocumento.ToString)
                    sQuery.Value = sQuery.Value.Replace("@TO", sTablaOrigen)

                    sboConsulta = oConexion.Sbo_DI.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsulta.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    sboConsulta.MoveFirst()

                    'Agregamos información de impuestos del pago
                    sboDataHijas = sboData.Child("BXP_INM_PAGS_IMPSTS")

                    For iIndice = 0 To sboConsulta.RecordCount - 1
                        sboDataHija = sboDataHijas.Add()

                        sboDataHija.SetProperty("U_BXP_INM_TIMP", sboConsulta.Fields.Item("TipoImpuesto").Value.ToString)
                        sboDataHija.SetProperty("U_BXP_INM_BSEP", CDbl(sboConsulta.Fields.Item("Base").Value.ToString))
                        sboDataHija.SetProperty("U_BXP_INM_CIMP", sboConsulta.Fields.Item("CodImpuesto").Value.ToString)
                        sboDataHija.SetProperty("U_BXP_INM_TFAP", sboConsulta.Fields.Item("TipoFactor").Value.ToString)
                        sboDataHija.SetProperty("U_BXP_INM_TOCP", CDbl(sboConsulta.Fields.Item("TasaCuota").Value.ToString))
                        sboDataHija.SetProperty("U_BXP_INM_IMPP", CDbl(sboConsulta.Fields.Item("Importe").Value.ToString))

                        sboDataHija.SetProperty("U_BXP_INM_FOPA", sboConsulta.Fields.Item("FormaDePagoP").Value.ToString)

                        sboConsulta.MoveNext()
                    Next

                    'Obtenemos los datos de documentos relacionados al pago
                    sQuery = Funciones.Genericas.LeerQuery(oConexion, "BXP_ObtenerCarga_Pagos_DocsRel.sql")

                    sQuery.Value = sQuery.Value.Replace("@1", iDocEntryDocumento.ToString)
                    sQuery.Value = sQuery.Value.Replace("@TO", sTablaOrigen)

                    sboConsulta = oConexion.Sbo_DI.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsulta.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    sboConsulta.MoveFirst()

                    oConexion.MostrarMensaje("BXP_INM_PAGS_HEADER 4...", Principal.FormasMensajes.BarraEstado)

                    'Agregamos información de documentos relacionados al pago
                    sboDataHijas = sboData.Child("BXP_INM_PAGS_DOCREL")

                    For iIndice = 0 To sboConsulta.RecordCount - 1
                        sboDataHija = sboDataHijas.Add()

                        sboDataHija.SetProperty("U_BXP_INM_TIPD", sboConsulta.Fields.Item("TipoDocumento").Value.ToString)
                        sboDataHija.SetProperty("U_BXP_INM_DCED", sboConsulta.Fields.Item("DocEntryDoc").Value.ToString)
                        sboDataHija.SetProperty("U_BXP_INM_UIDD", sboConsulta.Fields.Item("UUID").Value.ToString)
                        sboDataHija.SetProperty("U_BXP_INM_SERD", sboConsulta.Fields.Item("Serie").Value.ToString)
                        sboDataHija.SetProperty("U_BXP_INM_FOLD", sboConsulta.Fields.Item("Folio").Value.ToString)
                        sboDataHija.SetProperty("U_BXP_INM_MDAD", sboConsulta.Fields.Item("Moneda").Value.ToString)
                        sboDataHija.SetProperty("U_BXP_INM_TPCD", CDbl(sboConsulta.Fields.Item("TipoCambio").Value.ToString))
                        sboDataHija.SetProperty("U_BXP_INM_NUMP", CDbl(sboConsulta.Fields.Item("Parcialidad").Value.ToString))
                        sboDataHija.SetProperty("U_BXP_INM_IPSA", CDbl(sboConsulta.Fields.Item("ImpSaldoAnt").Value.ToString))
                        sboDataHija.SetProperty("U_BXP_INM_IPPD", CDbl(sboConsulta.Fields.Item("ImpPagado").Value.ToString))
                        sboDataHija.SetProperty("U_BXP_INM_ISIA", CDbl(sboConsulta.Fields.Item("ImpSaldoInsoluto").Value.ToString))
                        sboDataHija.SetProperty("U_BXP_INM_OIMD", sboConsulta.Fields.Item("ObjetoImp").Value.ToString)

                        sboDataHija.SetProperty("U_BXP_INM_FOPA", sboConsulta.Fields.Item("FormaDePagoP").Value.ToString)
                        sboDataHija.SetProperty("U_BXP_INM_IDDR", sboConsulta.Fields.Item("InvoiceId").Value.ToString)

                        sboConsulta.MoveNext()
                    Next

                    'Obtenemos los datos de impuestos de los documentos
                    sQuery = Funciones.Genericas.LeerQuery(oConexion, "BXP_ObtenerCarga_Pagos_ImpDocsRel.sql")

                    sQuery.Value = sQuery.Value.Replace("@1", iDocEntryDocumento.ToString)
                    sQuery.Value = sQuery.Value.Replace("@TO", sTablaOrigen)

                    sboConsulta = oConexion.Sbo_DI.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sboConsulta.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    sboConsulta.MoveFirst()

                    oConexion.MostrarMensaje("BXP_INM_PAGS_HEADER 5...", Principal.FormasMensajes.BarraEstado)

                    'Agregamos información de impuestos de los documentos
                    sboDataHijas = sboData.Child("BXP_INM_PAGS_IMDORE")

                    For iIndice = 0 To sboConsulta.RecordCount - 1
                        sboDataHija = sboDataHijas.Add()

                        If sboConsulta.Fields.Item("TipoImpuesto").Value.ToString = "T" Then
                            'sboDataHija.SetProperty("U_BXP_INM_IDDR", (iIndice + 1).ToString)
                            sboDataHija.SetProperty("U_BXP_INM_IDDR", sboConsulta.Fields.Item("LineaConcepto").Value.ToString)
                        Else
                            'sboDataHija.SetProperty("U_BXP_INM_IDDR", (iIndice).ToString)
                            sboDataHija.SetProperty("U_BXP_INM_IDDR", sboConsulta.Fields.Item("LineaConcepto").Value.ToString)
                        End If

                        sboDataHija.SetProperty("U_BXP_INM_TIMP", sboConsulta.Fields.Item("TipoImpuesto").Value.ToString)
                        sboDataHija.SetProperty("U_BXP_INM_BSED", CDbl(sboConsulta.Fields.Item("Base").Value.ToString))
                        sboDataHija.SetProperty("U_BXP_INM_CIMD", sboConsulta.Fields.Item("CodImpuesto").Value.ToString)
                        sboDataHija.SetProperty("U_BXP_INM_TFAD", sboConsulta.Fields.Item("TipoFactor").Value.ToString)
                        sboDataHija.SetProperty("U_BXP_INM_TOCD", CDbl(sboConsulta.Fields.Item("TasaCuota").Value.ToString))
                        sboDataHija.SetProperty("U_BXP_INM_IMPD", CDbl(sboConsulta.Fields.Item("Importe").Value.ToString))

                        sboDataHija.SetProperty("U_BXP_INM_FOPA", sboConsulta.Fields.Item("FormaDePagoP").Value.ToString)

                        sboConsulta.MoveNext()
                    Next
                End If

                oConexion.MostrarMensaje("AgregaRegistroCFDI 13", Principal.FormasMensajes.BarraEstado)

                'Agregamos el registro
                If oConexion.Sbo_DI.InTransaction Then
                    oConexion.Sbo_DI.EndTransaction(BoWfTransOpt.wf_Commit)
                End If

                oConexion.MostrarMensaje("AgregaRegistroCFDI 14", Principal.FormasMensajes.BarraEstado)

                oConexion.Sbo_DI.StartTransaction()

                sboParametrosGnrls = sboServicioGnrl.Add(sboData)

                'Obtenemos el DocEntry generado
                iDocEntryCFDI = CInt(sboParametrosGnrls.GetProperty("DocEntry").ToString.Trim)

                oConexion.MostrarMensaje("AgregaRegistroCFDI 15", Principal.FormasMensajes.BarraEstado)

                'Limpiamos objetos
                Funciones.Genericas.LiberaObjeto(oConexion, sboConsulta)
                Funciones.Genericas.LiberaObjeto(oConexion, sboServicioCmpn)
                Funciones.Genericas.LiberaObjeto(oConexion, sboServicioGnrl)
                Funciones.Genericas.LiberaObjeto(oConexion, sboData)
                Funciones.Genericas.LiberaObjeto(oConexion, sboDataHijas)
                Funciones.Genericas.LiberaObjeto(oConexion, sboDataHija)
                Funciones.Genericas.LiberaObjeto(oConexion, sboParametrosGnrls)

                oConexion.MostrarMensaje("AgregaRegistroCFDI 16", Principal.FormasMensajes.BarraEstado)

                'Agregamos al documento el DocEntry de los datos fiscales
                Select Case eTipoDoc
                    Case TiposDoc.FD
                        sboDoc = oConexion.Sbo_DI.GetBusinessObject(BoObjectTypes.oInvoices)
                    Case TiposDoc.FA
                        sboDoc = oConexion.Sbo_DI.GetBusinessObject(BoObjectTypes.oDownPayments)
                    Case TiposDoc.NC
                        sboDoc = oConexion.Sbo_DI.GetBusinessObject(BoObjectTypes.oCreditNotes)
                    Case TiposDoc.PG
                        sboPago = oConexion.Sbo_DI.GetBusinessObject(BoObjectTypes.oIncomingPayments)
                    Case TiposDoc.CP
                        sboDoc = oConexion.Sbo_DI.GetBusinessObject(BoObjectTypes.oDeliveryNotes)
                    Case TiposDoc.TS
                        sboTransfert = oConexion.Sbo_DI.GetBusinessObject(BoObjectTypes.oStockTransfer)
                    Case TiposDoc.SA
                        sboDoc = oConexion.Sbo_DI.GetBusinessObject(BoObjectTypes.oInventoryGenExit)
                    Case Else
                        sError = "Documento origen no soportado, contacte a desarrollo"

                        oConexion.Sbo_DI.EndTransaction(BoWfTransOpt.wf_RollBack)

                        Return False
                End Select

                oConexion.MostrarMensaje("AgregaRegistroCFDI 17", Principal.FormasMensajes.BarraEstado)

                Select Case eTipoDoc
                    Case TiposDoc.FD, TiposDoc.FA, TiposDoc.NC, TiposDoc.CP, TiposDoc.SA
                        If Not sboDoc.GetByKey(iDocEntryDocumento) Then
                            sError = "Error al recuperar el documento origen para sincronizar registros, contacte a desarrollo"

                            oConexion.Sbo_DI.EndTransaction(BoWfTransOpt.wf_RollBack)

                            Return False
                        End If

                        oConexion.MostrarMensaje("AgregaRegistroCFDI 18", Principal.FormasMensajes.BarraEstado)

                        sboDoc.UserFields.Fields.Item("U_BXP_INM_DETM").Value = iDocEntryCFDI.ToString

                        oConexion.MostrarMensaje("AgregaRegistroCFDI 19", Principal.FormasMensajes.BarraEstado)

                        If sboDoc.Update <> 0 Then
                            Throw New Exception(String.Format("{0} - {1}", oConexion.Sbo_DI.GetLastErrorCode, oConexion.Sbo_DI.GetLastErrorDescription))
                        End If

                        oConexion.MostrarMensaje("AgregaRegistroCFDI 20", Principal.FormasMensajes.BarraEstado)

                        oConexion.Sbo_DI.EndTransaction(BoWfTransOpt.wf_Commit)

                        oConexion.MostrarMensaje("AgregaRegistroCFDI 21", Principal.FormasMensajes.BarraEstado)

                    Case TiposDoc.PG
                        If Not sboPago.GetByKey(iDocEntryDocumento) Then
                            sError = "Error al recuperar el documento origen para sincronizar registros, contacte a desarrollo"

                            oConexion.Sbo_DI.EndTransaction(BoWfTransOpt.wf_RollBack)

                            Return False
                        End If

                        sboPago.UserFields.Fields.Item("U_BXP_INM_DETM").Value = iDocEntryCFDI.ToString

                        If sboPago.Update <> 0 Then
                            Throw New Exception(String.Format("{0} - {1}", oConexion.Sbo_DI.GetLastErrorCode, oConexion.Sbo_DI.GetLastErrorDescription))
                        End If

                        oConexion.Sbo_DI.EndTransaction(BoWfTransOpt.wf_Commit)
                    Case TiposDoc.TS
                        If Not sboTransfert.GetByKey(iDocEntryDocumento) Then
                            sError = "Error al recuperar el documento origen para sincronizar registros, contacte a desarrollo"

                            oConexion.Sbo_DI.EndTransaction(BoWfTransOpt.wf_RollBack)

                            Return False
                        End If

                        sboTransfert.UserFields.Fields.Item("U_BXP_INM_DETM").Value = iDocEntryCFDI.ToString

                        If sboTransfert.Update <> 0 Then
                            Throw New Exception(String.Format("{0} - {1}", oConexion.Sbo_DI.GetLastErrorCode, oConexion.Sbo_DI.GetLastErrorDescription))
                        End If

                        oConexion.Sbo_DI.EndTransaction(BoWfTransOpt.wf_Commit)
                End Select

                oConexion.MostrarMensaje("AgregaRegistroCFDI 22", Principal.FormasMensajes.BarraEstado)

                'Limpiamos objetos
                Funciones.Genericas.LiberaObjeto(oConexion, sboDoc)
                Funciones.Genericas.LiberaObjeto(oConexion, sboPago)
                Funciones.Genericas.LiberaObjeto(oConexion, sboTransfert)

                oConexion.MostrarMensaje("AgregaRegistroCFDI 23", Principal.FormasMensajes.BarraEstado)

                'Si esta activo el timbrado automático
                If bTimbrar Then
                    oTimbrado = New BXP_TimbradoInvoiceManager.BXP.TimbrarCFDI(oConexion.Sbo_DI, oConexion.Sbo_Aplicacion, 0, Variables.Globales.RutaLog)

                    oTimbrado.DocEntryCFDI = iDocEntryCFDI
                    oTimbrado.DocEntryDoc = iDocEntryDocumento
                    oTimbrado.DocNumDoc = iDocNumDocumento
                    oTimbrado.PAC = sPACTimbrado
                    oTimbrado.Modo = sModoTimbrado

                    Select Case eTipoDoc
                        Case TiposDoc.FD
                            oTimbrado.TipoDoc = CFDI.TiposDoc.FD
                        Case TiposDoc.FA
                            oTimbrado.TipoDoc = CFDI.TiposDoc.FA
                        Case TiposDoc.NC
                            oTimbrado.TipoDoc = CFDI.TiposDoc.NC
                        Case TiposDoc.PG
                            oTimbrado.TipoDoc = CFDI.TiposDoc.PG
                        Case TiposDoc.TS
                            oTimbrado.TipoDoc = CFDI.TiposDoc.TS
                        Case TiposDoc.SA
                            oTimbrado.TipoDoc = CFDI.TiposDoc.SA
                        Case TiposDoc.CP
                            oTimbrado.TipoDoc = CFDI.TiposDoc.CP
                        Case Else
                            sError = "Este documento no esta soportado, contacte a desarrollo"

                            Return False
                    End Select

                    If Not oTimbrado.ProcesarTimbrado(False, String.Empty, sError) Then
                        If Not oTimbrado.GuardarError(False, String.Empty, sError) Then
                            Return False
                        End If
                    End If
                End If

                oConexion.MostrarMensaje("CargaVentana ", BXP.Principal.FormasMensajes.BarraEstado)

                'If bAbrirVentana Then
                '    'Mandamos cargar la ventana
                '    If Not CargaVentana(oConexion, sError) Then
                '        Return False
                '    End If
                'End If

                Return True
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                If oConexion.Sbo_DI.InTransaction Then
                    oConexion.Sbo_DI.EndTransaction(BoWfTransOpt.wf_RollBack)
                End If

                Return False
            Finally
                Funciones.Genericas.LiberaObjeto(oConexion, sboServicioCmpn)
                Funciones.Genericas.LiberaObjeto(oConexion, sboServicioGnrl)
                Funciones.Genericas.LiberaObjeto(oConexion, sboData)
                Funciones.Genericas.LiberaObjeto(oConexion, sboDataHijas)
                Funciones.Genericas.LiberaObjeto(oConexion, sboDataHija)
                Funciones.Genericas.LiberaObjeto(oConexion, sboParametrosGnrls)
                Funciones.Genericas.LiberaObjeto(oConexion, sboDoc)
                Funciones.Genericas.LiberaObjeto(oConexion, sboPago)
            End Try
        End Function

        Protected Friend Function CargaVentana(ByRef oConexion As BXP.Principal, ByRef sError As String) As Boolean

            Dim sboParametros As FormCreationParams = Nothing
            Dim sboForma As Form = Nothing

            Dim sboConsulta As Recordset = Nothing
            Dim sQuery As SupportLayer.ST.ConsultaSQL

            Try

                oConexion.MostrarMensaje("CargaVentana 1", Principal.FormasMensajes.BarraEstado, BoStatusBarMessageType.smt_Success)

                'sQuery = Funciones.Genericas.LeerQuery(oConexion, "BXP_ObtenerAcceso.sql")

                'sQuery.Value = sQuery.Value.Replace("@1", oConexion.Sbo_Aplicacion.Company.UserName)

                'sboConsulta = oConexion.Sbo_DI.GetBusinessObject(BoObjectTypes.BoRecordset)
                'sboConsulta.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                'sboConsulta.MoveFirst()

                'Inicializamos los parametros con el XML
                sboParametros = oConexion.Sbo_Aplicacion.CreateObject(BoCreatableObjectType.cot_FormCreationParams)

                If oConexion.Sbo_Aplicacion.Company.UserName = "manager" Or oConexion.Sbo_Aplicacion.Company.UserName = "MANAGER" Or oConexion.Sbo_Aplicacion.Company.UserName = "jesus.estrada" Or oConexion.Sbo_Aplicacion.Company.UserName = "itzel.garcia" Then
                    'If sboConsulta.RecordCount > 0 Then
                    sboParametros.XmlData = Funciones.Genericas.LeerEmbebido(oConexion, "BXP_INM_CFDI_FM_M.xml")
                Else
                    sboParametros.XmlData = Funciones.Genericas.LeerEmbebido(oConexion, "BXP_INM_CFDI_FM.xml")
                End If

                oConexion.MostrarMensaje("CargaVentana 2", Principal.FormasMensajes.BarraEstado, BoStatusBarMessageType.smt_Success)

                sboForma = oConexion.Sbo_Aplicacion.Forms.AddEx(sboParametros)

                oConexion.MostrarMensaje("CargaVentana 3", Principal.FormasMensajes.BarraEstado, BoStatusBarMessageType.smt_Success)

                'Cargamos los datos de la configuración

                oConexion.MostrarMensaje("CargaVentana 4", Principal.FormasMensajes.BarraEstado, BoStatusBarMessageType.smt_Success)

                If Not CargaDatos(oConexion, sboForma, sError) Then

                    oConexion.MostrarMensaje("CargaVentana 5", Principal.FormasMensajes.BarraEstado, BoStatusBarMessageType.smt_Success)

                    sboForma.Items.Item("2").Click(BoCellClickType.ct_Regular)
                    Return False
                End If

                If Not ControlaEstados(oConexion, sboForma, sError) Then

                    oConexion.MostrarMensaje("CargaVentana 6", Principal.FormasMensajes.BarraEstado, BoStatusBarMessageType.smt_Success)

                    sboForma.Items.Item("2").Click(BoCellClickType.ct_Regular)

                    Return False
                End If

                sboForma.Visible = True

                oConexion.MostrarMensaje("Ventana de Datos fiscales cargada con exito", Principal.FormasMensajes.BarraEstado, BoStatusBarMessageType.smt_Success)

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

        Private Function CargaDatos(ByRef oConexion As BXP.Principal, ByRef sboForma As Form, ByRef sError As String) As Boolean

            Try
                'Recuperamos el registro de datos fiscales
                CType(sboForma.Items.Item("etIdTimb").Specific, EditText).Value = iDocEntryCFDI

                If oConexion.Sbo_DI.Version < 930000 Then
                    'sboForma.Items.Item("1").Click()

                    'sboForma.Items.Item("fdComprob").Click()

                    'sboForma.Items.Item("etIdTimb").Enabled = False
                Else
                    sboForma.Items.Item("1").Click(BoCellClickType.ct_Regular)

                    sboForma.Items.Item("fdComprob").Click(BoCellClickType.ct_Regular)

                    sboForma.Items.Item("etIdTimb").Enabled = False
                End If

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

        Private Function ControlaEstados(ByRef oConexion As BXP.Principal, ByRef sboForma As Form, ByRef sError As String) As Boolean

            Try
                sboForma.Items.Item("btGenPDF").Enabled = True
                sboForma.Items.Item("btGenXML").Enabled = True
                sboForma.Items.Item("btGenXML").Enabled = True
                sboForma.Items.Item("btTimbrar").Enabled = True

                sboForma.Items.Item("btGenAde").Enabled = True
                sboForma.Items.Item("btGenCan").Enabled = True
                sboForma.Items.Item("btGenVer").Enabled = True

                'btGenAde
                'Select Case CType(sboForma.Items.Item("cbEstado").Specific, ComboBox).Selected.Value
                'Case "T", "C"
                'Controlamos botón timbrado y generar PDF
                'sboForma.Items.Item("btTimbrar").Enabled = False
                'sboForma.Items.Item("btGenPDF").Enabled = True
                'Case "P", "E", "I"
                'Controlamos botón timbrado y generar PDF
                'sboForma.Items.Item("btTimbrar").Enabled = True
                'sboForma.Items.Item("btGenPDF").Enabled = False

                '        'Validamos campos de comprobante, si alguno esta vacío lo habilitamos
                '        If CType(sboForma.Items.Item("etCUsoCFDI").Specific, EditText).Value = String.Empty Then
                '            sboForma.Items.Item("etCUsoCFDI").Enabled = True
                '        End If

                '        If CType(sboForma.Items.Item("etCExport").Specific, EditText).Value = String.Empty Then
                '            sboForma.Items.Item("etCExport").Enabled = True
                '        End If

                '        If CType(sboForma.Items.Item("etCFormaPg").Specific, EditText).Value = String.Empty Then
                '            sboForma.Items.Item("etCFormaPg").Enabled = True
                '        End If

                '        If CType(sboForma.Items.Item("etCMtdoPg").Specific, EditText).Value = String.Empty Then
                '            sboForma.Items.Item("etCMtdoPg").Enabled = True
                '        End If

                '        If CType(sboForma.Items.Item("etClvPAC").Specific, EditText).Value = String.Empty Then
                '            sboForma.Items.Item("etClvPAC").Enabled = True
                '        End If

                '        If CType(sboForma.Items.Item("etCPaisRe").Specific, EditText).Value = String.Empty Then
                '            sboForma.Items.Item("etCPaisRe").Enabled = True
                '        End If

                '        If CType(sboForma.Items.Item("etDoFiRe").Specific, EditText).Value = String.Empty Then
                '            sboForma.Items.Item("etDoFiRe").Enabled = True
                '        End If

                '        If CType(sboForma.Items.Item("etReIdFiRe").Specific, EditText).Value = String.Empty Then
                '            sboForma.Items.Item("etReIdFiRe").Enabled = True
                '        End If

                '        'Comprobante global
                '        If CType(sboForma.Items.Item("etCPeriod").Specific, EditText).Value = String.Empty Then
                '            sboForma.Items.Item("etCPeriod").Enabled = True
                '        End If

                '        If CType(sboForma.Items.Item("etCMeses").Specific, EditText).Value = String.Empty Then
                '            sboForma.Items.Item("etCMeses").Enabled = True
                '        End If

                '        If CType(sboForma.Items.Item("etAnioCmGb").Specific, EditText).Value = "0" Then
                '            sboForma.Items.Item("etAnioCmGb").Enabled = True
                '        End If

                '        'PCECFDI o PCGCFDISP
                '        If CType(sboForma.Items.Item("etNumOpEsp").Specific, EditText).Value = String.Empty Then
                '            sboForma.Items.Item("etNumOpEsp").Enabled = True
                '        End If

                '        'Lugar expedición
                '        If CType(sboForma.Items.Item("etCPOr").Specific, EditText).Value = String.Empty Then
                '            sboForma.Items.Item("etCPOr").Enabled = True
                '        End If
                'Case Else
                'No hace nada
                'End Select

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

        Private Function ManejaChooseFormList(ByRef oConexion As BXP.Principal, ByVal sFormaUID As String, ByRef sboChooseEvento As IChooseFromListEvent, ByRef sError As String) As Boolean

            Dim iFilaMatriz As Integer
            Dim sboForma As Form = Nothing
            Dim sboTablaDatos As DataTable = Nothing

            Try
                'Recuperamos la forma
                sboForma = oConexion.Sbo_Aplicacion.Forms.Item(sFormaUID)

                'Obtenemos el registro seleccionado
                sboTablaDatos = sboChooseEvento.SelectedObjects

                'Si no trae nada es porque se cancelo la selección
                If sboTablaDatos Is Nothing OrElse sboTablaDatos.Rows.Count = 0 Then
                    Return True
                End If

                'Validamos que choose lanzó el evento
                Select Case sboChooseEvento.ChooseFromListUID
                    Case "cfCMtdPago"
                        CType(sboForma.Items.Item("etDMtdoPg").Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_DESC", 0)
                        CType(sboForma.Items.Item("etCMtdoPg").Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_MEPA", 0)
                    Case "cfExport"
                        CType(sboForma.Items.Item("etDExport").Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_DESC", 0)
                        CType(sboForma.Items.Item("etCExport").Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_EXPR", 0)
                    Case "cfPeriodcd"
                        CType(sboForma.Items.Item("etDPeriod").Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_DESC", 0)
                        CType(sboForma.Items.Item("etCPeriod").Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_PRDD", 0)
                    Case "cfMeses"
                        CType(sboForma.Items.Item("etDMeses").Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_DESC", 0)
                        CType(sboForma.Items.Item("etCMeses").Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_CMES", 0)
                    Case "cfFrmaPago"
                        CType(sboForma.Items.Item("etDFormaPg").Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_DESC", 0)
                        CType(sboForma.Items.Item("etCFormaPg").Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_FOPA", 0)
                    Case "cfUsoCFDI"
                        CType(sboForma.Items.Item("etDUsoCFDI").Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_DESC", 0)
                        CType(sboForma.Items.Item("etCUsoCFDI").Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_USOC", 0)
                    Case "cfMoneda"
                        CType(sboForma.Items.Item("etMoneda").Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_MNDA", 0)
                    Case "cfPais"
                        CType(sboForma.Items.Item("etDPaisRe").Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_DESC", 0)
                        CType(sboForma.Items.Item("etCPaisRe").Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_PAIS", 0)
                    Case "cfRegFisE"
                        CType(sboForma.Items.Item("etDReFiEm").Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_DESC", 0)
                        CType(sboForma.Items.Item("etCReFiEm").Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_REFI", 0)
                    Case "cfRegFisR"
                        CType(sboForma.Items.Item("etDReFiRe").Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_DESC", 0)
                        CType(sboForma.Items.Item("etCReFiRe").Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_REFI", 0)
                    Case "cfRegFisT"
                        If sboChooseEvento.ItemUID = "mtCntTrcrs" Then
                            iFilaMatriz = sboChooseEvento.Row

                            CType(CType(sboForma.Items.Item("mtCntTrcrs").Specific, Matrix).Columns.Item("clDRegFis").Cells.Item(iFilaMatriz).Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_DESC", 0)
                            CType(CType(sboForma.Items.Item("mtCntTrcrs").Specific, Matrix).Columns.Item("clCRegFis").Cells.Item(iFilaMatriz).Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_REFI", 0)
                        End If
                    Case "cfCodPosR"
                        CType(sboForma.Items.Item("etDoFiRe").Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_COPO", 0)
                    Case "cfCodPosE"
                        CType(sboForma.Items.Item("etCPOr").Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_COPO", 0)
                    Case "cfCodPosT"
                        If sboChooseEvento.ItemUID = "mtCntTrcrs" Then
                            iFilaMatriz = sboChooseEvento.Row

                            CType(CType(sboForma.Items.Item("mtCntTrcrs").Specific, Matrix).Columns.Item("clCodPos").Cells.Item(iFilaMatriz).Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_COPO", 0)

                        End If
                    Case "cfObjImpst"
                        If sboChooseEvento.ItemUID = "mtConcepts" Then
                            iFilaMatriz = sboChooseEvento.Row

                            CType(CType(sboForma.Items.Item("mtConcepts").Specific, Matrix).Columns.Item("clAplcImp").Cells.Item(iFilaMatriz).Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_OIMP", 0)
                        End If
                    Case "cfImpuesto"
                        If sboChooseEvento.ItemUID = "mtImpsts" Then
                            iFilaMatriz = sboChooseEvento.Row

                            CType(CType(sboForma.Items.Item("mtImpsts").Specific, Matrix).Columns.Item("clDscImpst").Cells.Item(iFilaMatriz).Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_DESC", 0)
                            CType(CType(sboForma.Items.Item("mtImpsts").Specific, Matrix).Columns.Item("clClvImpst").Cells.Item(iFilaMatriz).Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_CIMP", 0)
                        End If
                    Case "cfTipFctor"
                        If sboChooseEvento.ItemUID = "mtImpsts" Then
                            iFilaMatriz = sboChooseEvento.Row

                            CType(CType(sboForma.Items.Item("mtImpsts").Specific, Matrix).Columns.Item("clTipoFact").Cells.Item(iFilaMatriz).Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_TIFA", 0)
                        End If
                    Case "cfTipoRel"
                        If sboChooseEvento.ItemUID = "mtDocRel" Then
                            iFilaMatriz = sboChooseEvento.Row

                            CType(CType(sboForma.Items.Item("mtDocRel").Specific, Matrix).Columns.Item("clDRel").Cells.Item(iFilaMatriz).Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_DESC", 0)
                            CType(CType(sboForma.Items.Item("mtDocRel").Specific, Matrix).Columns.Item("clCRel").Cells.Item(iFilaMatriz).Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_TIRE", 0)
                        End If
                    Case "cfClvUndC"
                        If sboChooseEvento.ItemUID = "mtConcepts" Then
                            iFilaMatriz = sboChooseEvento.Row

                            CType(CType(sboForma.Items.Item("mtConcepts").Specific, Matrix).Columns.Item("clDscUnd").Cells.Item(iFilaMatriz).Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_NOMU", 0)
                            CType(CType(sboForma.Items.Item("mtConcepts").Specific, Matrix).Columns.Item("clClvUnd").Cells.Item(iFilaMatriz).Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_CLVU", 0)
                        End If
                    Case "cfClvUndP"
                        If sboChooseEvento.ItemUID = "mtParte" Then
                            iFilaMatriz = sboChooseEvento.Row

                            CType(CType(sboForma.Items.Item("mtParte").Specific, Matrix).Columns.Item("clDUnid").Cells.Item(iFilaMatriz).Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_NOMU", 0)
                            CType(CType(sboForma.Items.Item("mtParte").Specific, Matrix).Columns.Item("clCUnid").Cells.Item(iFilaMatriz).Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_CLVU", 0)
                        End If
                    Case "cfCPrdSrvC"
                        If sboChooseEvento.ItemUID = "mtConcepts" Then
                            iFilaMatriz = sboChooseEvento.Row

                            CType(CType(sboForma.Items.Item("mtConcepts").Specific, Matrix).Columns.Item("clTipoPoS").Cells.Item(iFilaMatriz).Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_TPOS", 0)
                            CType(CType(sboForma.Items.Item("mtConcepts").Specific, Matrix).Columns.Item("clDvsnPoS").Cells.Item(iFilaMatriz).Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_DPOS", 0)
                            CType(CType(sboForma.Items.Item("mtConcepts").Specific, Matrix).Columns.Item("clGrpPoS").Cells.Item(iFilaMatriz).Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_GPOS", 0)
                            CType(CType(sboForma.Items.Item("mtConcepts").Specific, Matrix).Columns.Item("clClasePoS").Cells.Item(iFilaMatriz).Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_SPOS", 0)
                            CType(CType(sboForma.Items.Item("mtConcepts").Specific, Matrix).Columns.Item("clClvPoS").Cells.Item(iFilaMatriz).Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_CPOS", 0)
                        End If
                    Case "cfCPrdSrvP"
                        If sboChooseEvento.ItemUID = "mtParte" Then
                            iFilaMatriz = sboChooseEvento.Row

                            CType(CType(sboForma.Items.Item("mtParte").Specific, Matrix).Columns.Item("clClvPoS").Cells.Item(iFilaMatriz).Specific, EditText).Value = sboTablaDatos.GetValue("U_BXP_CFDI_CPOS", 0)
                        End If
                    Case Else
                        'No hace nada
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
                Funciones.Genericas.LiberaObjeto(oConexion, sboTablaDatos)
            End Try
        End Function

        Private Function ValidaMandarTimbrar(ByRef oConexion As BXP.Principal, ByVal sFormaUId As String, ByRef sError As String) As Boolean

            Dim sboForma As Form = Nothing

            Try
                'Recuperamos la forma
                sboForma = oConexion.Sbo_Aplicacion.Forms.Item(sFormaUId)

                'Validamos que no este en modo update, add o find
                If sboForma.Mode <> BoFormMode.fm_OK_MODE Then
                    oConexion.MostrarMensaje("Para timbrar primero deje el registro actualizado y la forma debe estar en el modo Ok", Principal.FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Warning)

                    Return False
                End If

                'Validamos que el documento no este timbrado o cancelado
                If CType(sboForma.Items.Item("cbEstado").Specific, ComboBox).Selected.Value = "T" OrElse CType(sboForma.Items.Item("cbEstado").Specific, ComboBox).Selected.Value = "C" Then
                    oConexion.MostrarMensaje("El documento ya esta timbrado o cancelado", Principal.FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Warning)

                    Return False
                End If

                'Si el documento esta como irrelevante no se hace nada
                If CType(sboForma.Items.Item("cbEstado").Specific, ComboBox).Selected.Value = "I" Then
                    oConexion.MostrarMensaje("Cambie el estado del documento de Irrelevante a Pendiente", Principal.FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Warning)

                    Return False
                End If

                Return True
            Catch ex As Exception
                If sError = String.Empty Then
                    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                Else
                    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
                End If

                oConexion.MostrarMensaje(sError, Principal.FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Error)

                Return False
            Finally
                Funciones.Genericas.LiberaObjeto(oConexion, sboForma)
            End Try
        End Function

        Private Function RecuperarPDF(ByRef oConexion As BXP.Principal, ByVal sFormaUID As String, ByRef sError As String) As Boolean

            Dim sRutaTimbrado As String
            Dim sNombrePDF As String
            Dim sboForma As Form = Nothing
            Dim sboDataArchivos As DBDataSource = Nothing
            Dim oTimbrado As BXP_TimbradoInvoiceManager.BXP.TimbrarCFDI

            Try
                'Recuperamos el form
                sboForma = oConexion.Sbo_Aplicacion.Forms.Item(sFormaUID)

                Dim RutaRPT As String


                RutaRPT = Funciones.Genericas.ObtenerDirectorioAccesoSAP(oConexion, Variables.Globales.ViasAcceso.Anexos, sError)

                oConexion.MostrarMensaje("RutaRPT " + RutaRPT, Principal.FormasMensajes.BarraEstado)

                'Recuperamos de la tabla de archivos la ruta y nombre
                sboDataArchivos = sboForma.DataSources.DBDataSources.Item("@BXP_INM_CFDI_ARCHVS")

                sNombrePDF = sboDataArchivos.GetValue("U_BXP_INM_NOMB", 0).Replace(".xml", ".pdf").Trim

                If CType(sboForma.Items.Item("etTipOrig").Specific, EditText).Value.Trim() = "FD" Then
                    RutaRPT = RutaRPT + "RPT\" + "CFDI40_INV.RPT"
                ElseIf CType(sboForma.Items.Item("etTipOrig").Specific, EditText).Value.Trim() = "NC" Then
                    RutaRPT = RutaRPT + "RPT\" + "CFDI40_NC.RPT"
                ElseIf CType(sboForma.Items.Item("etTipOrig").Specific, EditText).Value.Trim() = "FA" Then
                    RutaRPT = RutaRPT + "RPT\" + "CFDI40_DPI.RPT"
                ElseIf CType(sboForma.Items.Item("etTipOrig").Specific, EditText).Value.Trim() = "CP" Then
                    RutaRPT = RutaRPT + "RPT\" + "CFDI40_CP.RPT"
                ElseIf CType(sboForma.Items.Item("etTipOrig").Specific, EditText).Value.Trim() = "TS" Then
                    RutaRPT = RutaRPT + "RPT\" + "CFDI40_TS.RPT"
                ElseIf CType(sboForma.Items.Item("etTipOrig").Specific, EditText).Value.Trim() = "PG" Then
                    RutaRPT = RutaRPT + "RPT\" + "CFDI40_PAG.RPT"
                End If

                sRutaTimbrado = sboDataArchivos.GetValue("U_BXP_INM_DIRE", 0).Replace(".xml", ".pdf").Trim

                oTimbrado = New BXP_TimbradoInvoiceManager.BXP.TimbrarCFDI(oConexion.Sbo_DI, oConexion.Sbo_Aplicacion, 0, Variables.Globales.RutaLog)


                oConexion.MostrarMensaje("sNombrePDF" + sNombrePDF, Principal.FormasMensajes.BarraEstado)
                oConexion.MostrarMensaje("sRutaTimbrado" + sRutaTimbrado, Principal.FormasMensajes.BarraEstado)


                oConexion.MostrarMensaje("Generando 1 RutaRPT 2 " + RutaRPT, Principal.FormasMensajes.BarraEstado)
                oConexion.MostrarMensaje("Generando 1 sNombreArchivo 2 " + sRutaTimbrado, Principal.FormasMensajes.BarraEstado)
                oConexion.MostrarMensaje("Generando 1 sRutaArchivo 2 " + sNombrePDF, Principal.FormasMensajes.BarraEstado)

                'Generamos el PDF
                If oTimbrado.GeneraPDF(RutaRPT, sRutaTimbrado, sNombrePDF, True, sFormaUID, sError) Then
                    'Actualizamos Registro de PDF en UDO de CFDI
                    'If Not oTimbrado.AgregaRegistroPDF(String.Format("{0}\{1}", sRutaTimbrado, sNombrePDF), sNombrePDF, True, sFormaUID, sError) Then
                    If Not oTimbrado.AgregaRegistroPDF(sRutaTimbrado, sNombrePDF, True, sFormaUID, sError) Then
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
                Funciones.Genericas.LiberaObjeto(oConexion, sboForma)
                Funciones.Genericas.LiberaObjeto(oConexion, sboDataArchivos)
            End Try
        End Function

        'MandaCancelar

        Private Function MandaCancelar(ByRef oConexion As BXP.Principal, ByVal sFormaUID As String, ByRef sError As String) As Boolean

            Dim oTimbrado As BXP_TimbradoInvoiceManager.BXP.TimbrarCFDI

            Try
                oTimbrado = New BXP_TimbradoInvoiceManager.BXP.TimbrarCFDI(oConexion.Sbo_DI, oConexion.Sbo_Aplicacion, 0, Variables.Globales.RutaLog)

                If Not oTimbrado.ProcesarCancelar(True, sFormaUID, sError) Then
                    oConexion.MostrarMensaje(sError, BXP.Principal.FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Error)

                    'If Not oTimbrado.GuardarError(True, sFormaUID, sError) Then
                    '    oConexion.MostrarMensaje(sError, BXP.Principal.FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Error)

                    '    Return False
                    'End If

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
            End Try
        End Function


        Private Function MandaVerificar(ByRef oConexion As BXP.Principal, ByVal sFormaUID As String, ByRef sError As String) As Boolean

            Dim oTimbrado As BXP_TimbradoInvoiceManager.BXP.TimbrarCFDI

            Try
                oTimbrado = New BXP_TimbradoInvoiceManager.BXP.TimbrarCFDI(oConexion.Sbo_DI, oConexion.Sbo_Aplicacion, 0, Variables.Globales.RutaLog)

                If Not oTimbrado.ProcesarVerificar(True, sFormaUID, sError) Then
                    oConexion.MostrarMensaje(sError, BXP.Principal.FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Error)

                    'If Not oTimbrado.GuardarError(True, sFormaUID, sError) Then
                    '    oConexion.MostrarMensaje(sError, BXP.Principal.FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Error)

                    '    Return False
                    'End If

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
            End Try
        End Function


        Private Function MandaTimbrar(ByRef oConexion As BXP.Principal, ByVal sFormaUID As String, ByRef sError As String) As Boolean

            Dim oTimbrado As BXP_TimbradoInvoiceManager.BXP.TimbrarCFDI

            Try
                oTimbrado = New BXP_TimbradoInvoiceManager.BXP.TimbrarCFDI(oConexion.Sbo_DI, oConexion.Sbo_Aplicacion, 0, Variables.Globales.RutaLog)

                If Not oTimbrado.ProcesarTimbrado(True, sFormaUID, sError) Then
                    oConexion.MostrarMensaje(sError, BXP.Principal.FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Error)

                    If Not oTimbrado.GuardarError(True, sFormaUID, sError) Then
                        oConexion.MostrarMensaje(sError, BXP.Principal.FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Error)

                        Return False
                    End If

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
            End Try
        End Function

        Private Function MandaXML(ByRef oConexion As BXP.Principal, ByVal sFormaUID As String, ByRef sError As String) As Boolean

            Dim oTimbrado As BXP_TimbradoInvoiceManager.BXP.TimbrarCFDI

            Try
                oTimbrado = New BXP_TimbradoInvoiceManager.BXP.TimbrarCFDI(oConexion.Sbo_DI, oConexion.Sbo_Aplicacion, 0, Variables.Globales.RutaLog)

                If Not oTimbrado.ProcesarXML(True, sFormaUID, sError) Then
                    oConexion.MostrarMensaje(sError, BXP.Principal.FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Error)

                    If Not oTimbrado.GuardarError(True, sFormaUID, sError) Then
                        oConexion.MostrarMensaje(sError, BXP.Principal.FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Error)

                        Return False
                    End If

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
            End Try
        End Function

        Private Function MandaAddenda(ByRef oConexion As BXP.Principal, ByVal sFormaUID As String, ByRef sError As String) As Boolean

            Dim oTimbrado As BXP_TimbradoInvoiceManager.BXP.TimbrarCFDI

            Try
                oTimbrado = New BXP_TimbradoInvoiceManager.BXP.TimbrarCFDI(oConexion.Sbo_DI, oConexion.Sbo_Aplicacion, 0, Variables.Globales.RutaLog)

                If Not oTimbrado.ProcesarAddenda(True, sFormaUID, sError) Then
                    oConexion.MostrarMensaje(sError, BXP.Principal.FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Error)

                    If Not oTimbrado.GuardarError(True, sFormaUID, sError) Then
                        oConexion.MostrarMensaje(sError, BXP.Principal.FormasMensajes.Caja_y_Barra, BoStatusBarMessageType.smt_Error)

                        Return False
                    End If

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
            End Try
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
#End Region
    End Class
End Namespace