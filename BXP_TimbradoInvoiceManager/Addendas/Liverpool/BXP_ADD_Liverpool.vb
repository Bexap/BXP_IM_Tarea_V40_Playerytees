Imports System.IO
Imports SAPbobsCOM
Imports SAPbouiCOM
Imports System.Xml
Imports System.Text
Imports System.Reflection
Imports SupportSAP

Public Class BXP_ADD_Liverpool

    Public Enum AccionesNodo
        Abrir = 0
        Cerrar = 1
    End Enum


    Public Function integrateAddenda(ByVal xmlCFDI As BXP.FormatoXML, ByVal iDocEntry As Integer, ByVal sTipo As String) As BXP.FormatoXML

        Try
            Dim Addenda As String = ""

            Dim sboConsultaAddenda As Recordset = Nothing
            Dim sboConsultaAddenda_01 As Recordset = Nothing
            Dim sboConsultaAddenda_02 As Recordset = Nothing

            Dim sQuery As SupportLayer.ST.ConsultaSQL

            sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_S_2025.sql")

            sQuery.Value = sQuery.Value.Replace("@1", iDocEntry.ToString)

            sboConsultaAddenda = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
            sboConsultaAddenda.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

            sboConsultaAddenda.MoveFirst()

            Dim DocEntryDocAct As String = sboConsultaAddenda.Fields.Item("DocEntry").Value.ToString.Trim

            Addenda = sboConsultaAddenda.Fields.Item("U_BXP_Addenda").Value.ToString.Trim

            If Addenda = "LIV" Then

                sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_01_S_2025.sql")

                sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                sboConsultaAddenda_01 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                sboConsultaAddenda_01.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                sboConsultaAddenda_01.MoveFirst()

                sQuery = Funciones.Genericas.LeerQuery("BXP_Hana_ObtenerCFDI_Addenda_02_S_2025.sql")

                sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                sboConsultaAddenda_02 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                sboConsultaAddenda_02.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                sboConsultaAddenda_02.MoveFirst()


                Funciones.Genericas.MostrarMensaje("Addenda 4 " + sboConsultaAddenda_02.RecordCount.ToString, Variables.Globales.FormasMensajes.BarraEstado)

                xmlCFDI.Complemento(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                xmlCFDI.ComplementoDetallista()

                xmlCFDI.Detallista(BXP_ADD_Liverpool.AccionesNodo.Abrir)

                xmlCFDI.Detallista_requestForPaymentIdentification(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                xmlCFDI.Detallista_requestForPaymentIdentification(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                'RFPI_EntityType

                xmlCFDI.Detallista_entityType(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda.Fields.Item("RFPI_EntityType").Value.ToString.Trim)
                xmlCFDI.Detallista_entityType(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                Funciones.Genericas.MostrarMensaje("ZZZCode - " + sboConsultaAddenda_01.Fields.Item("ZZZCode").Value.ToString.Trim, Variables.Globales.FormasMensajes.BarraEstado)
                Funciones.Genericas.MostrarMensaje("Monto - " + sboConsultaAddenda_01.Fields.Item("Monto").Value.ToString.Trim, Variables.Globales.FormasMensajes.BarraEstado)
                Funciones.Genericas.MostrarMensaje("ZZZCode - " + sboConsultaAddenda_01.Fields.Item("OrdenDeCompra").Value.ToString.Trim, Variables.Globales.FormasMensajes.BarraEstado)
                Funciones.Genericas.MostrarMensaje("ZZZCode - " + sboConsultaAddenda_01.Fields.Item("FechaOrdenDeCompra").Value.ToString.Trim, Variables.Globales.FormasMensajes.BarraEstado)

                xmlCFDI.Detallista_specialInstruction(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("ZZZCode").Value.ToString.Trim)
                xmlCFDI.Detallista_specialInstruction(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                xmlCFDI.Detallista_text(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("Monto").Value.ToString.Trim)
                xmlCFDI.Detallista_text(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                Funciones.Genericas.MostrarMensaje("Addenda - 0", Variables.Globales.FormasMensajes.BarraEstado)

                xmlCFDI.Detallista_orderIdentification(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                xmlCFDI.Detallista_orderIdentification(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                Funciones.Genericas.MostrarMensaje("Addenda - 1", Variables.Globales.FormasMensajes.BarraEstado)

                xmlCFDI.Detallista_referenceIdentification(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("OrdenDeCompra").Value.ToString.Trim)
                xmlCFDI.Detallista_referenceIdentification(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                Funciones.Genericas.MostrarMensaje("Addenda - 2", Variables.Globales.FormasMensajes.BarraEstado)

                xmlCFDI.Detallista_ReferenceDate(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("FechaOrdenDeCompra").Value.ToString.Trim)
                xmlCFDI.Detallista_ReferenceDate(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                xmlCFDI.Detallista_AdditionalInformation(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                xmlCFDI.Detallista_AdditionalInformation(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                xmlCFDI.Detallista_referenceIdentification2(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("NumeroRemision").Value.ToString.Trim)
                xmlCFDI.Detallista_referenceIdentification2(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                xmlCFDI.Detallista_DeliveryNote(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                xmlCFDI.Detallista_DeliveryNote(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                xmlCFDI.Detallista_referenceIdentification3(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("ContraRecibo").Value.ToString.Trim)
                xmlCFDI.Detallista_referenceIdentification3(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                xmlCFDI.Detallista_ReferenceDate3(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("FechaContraRecibo").Value.ToString.Trim)
                xmlCFDI.Detallista_ReferenceDate3(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                xmlCFDI.Detallista_buyer(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                xmlCFDI.Detallista_buyer(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                Funciones.Genericas.MostrarMensaje("Addenda - 3", Variables.Globales.FormasMensajes.BarraEstado)

                xmlCFDI.Detallista_gln(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("U_EAN_Receptor").Value.ToString.Trim)
                xmlCFDI.Detallista_gln(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                Funciones.Genericas.MostrarMensaje("Addenda - 4", Variables.Globales.FormasMensajes.BarraEstado)

                xmlCFDI.Detallista_seller(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                xmlCFDI.Detallista_seller(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                Funciones.Genericas.MostrarMensaje("Addenda - 5", Variables.Globales.FormasMensajes.BarraEstado)

                xmlCFDI.Detallista_gln2(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("U_EAN_Proveedor").Value.ToString.Trim)
                xmlCFDI.Detallista_gln2(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                Funciones.Genericas.MostrarMensaje("Addenda - 6", Variables.Globales.FormasMensajes.BarraEstado)

                xmlCFDI.Detallista_alternatePartyIdentification2(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("U_ID_PROVEEDOR").Value.ToString.Trim)
                xmlCFDI.Detallista_alternatePartyIdentification2(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                Funciones.Genericas.MostrarMensaje("Addenda - 7", Variables.Globales.FormasMensajes.BarraEstado)

                xmlCFDI.Detallista_allowanceCharge(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                xmlCFDI.Detallista_allowanceCharge(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                Funciones.Genericas.MostrarMensaje("Addenda - 8", Variables.Globales.FormasMensajes.BarraEstado)

                xmlCFDI.Detallista_specialServicesType(BXP_ADD_Liverpool.AccionesNodo.Abrir, "AJ")
                xmlCFDI.Detallista_specialServicesType(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                Funciones.Genericas.MostrarMensaje("Addenda - 9", Variables.Globales.FormasMensajes.BarraEstado)

                xmlCFDI.Detallista_monetaryAmountOrPercentage(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                xmlCFDI.Detallista_monetaryAmountOrPercentage(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                Funciones.Genericas.MostrarMensaje("Addenda - 10", Variables.Globales.FormasMensajes.BarraEstado)

                xmlCFDI.Detallista_rate(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                xmlCFDI.Detallista_rate(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                Funciones.Genericas.MostrarMensaje("Addenda - 11", Variables.Globales.FormasMensajes.BarraEstado)

                xmlCFDI.Detallista_percentage(BXP_ADD_Liverpool.AccionesNodo.Abrir, CDbl(sboConsultaAddenda_01.Fields.Item("DiscPrcnt").Value.ToString.Trim))
                xmlCFDI.Detallista_percentage(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                Funciones.Genericas.MostrarMensaje("Addenda - 12", Variables.Globales.FormasMensajes.BarraEstado)

                sboConsultaAddenda_02.MoveFirst()

                Funciones.Genericas.MostrarMensaje("Addenda - 13 - " + sboConsultaAddenda_02.RecordCount.ToString, Variables.Globales.FormasMensajes.BarraEstado)

                For iIndiceAddenda = 0 To sboConsultaAddenda_02.RecordCount - 1

                    Funciones.Genericas.MostrarMensaje("Addenda - 14", Variables.Globales.FormasMensajes.BarraEstado)

                    xmlCFDI.Detallista_lineItem(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("lineItemSimpleInvoiceLineItemType").Value.ToString.Trim, sboConsultaAddenda_02.Fields.Item("VisOrder").Value.ToString.Trim)
                    xmlCFDI.Detallista_lineItem(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "", "")

                    Funciones.Genericas.MostrarMensaje("Addenda - 15", Variables.Globales.FormasMensajes.BarraEstado)

                    xmlCFDI.Detallista_tradeItemIdentification(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                    xmlCFDI.Detallista_tradeItemIdentification(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                    Funciones.Genericas.MostrarMensaje("Addenda - 16", Variables.Globales.FormasMensajes.BarraEstado)

                    xmlCFDI.Detallista_gtin(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("gtin").Value.ToString.Trim)
                    xmlCFDI.Detallista_gtin(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                    Funciones.Genericas.MostrarMensaje("Addenda - 17", Variables.Globales.FormasMensajes.BarraEstado)

                    xmlCFDI.Detallista_alternateTradeItemIdentification(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("gtin").Value.ToString.Trim, sboConsultaAddenda_02.Fields.Item("alternateTradeItemIdentificationtype").Value.ToString.Trim)
                    xmlCFDI.Detallista_alternateTradeItemIdentification(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "", "")

                    Funciones.Genericas.MostrarMensaje("Addenda - 18", Variables.Globales.FormasMensajes.BarraEstado)

                    xmlCFDI.Detallista_tradeItemDescriptionInformation(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                    xmlCFDI.Detallista_tradeItemDescriptionInformation(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                    Funciones.Genericas.MostrarMensaje("Addenda - 19", Variables.Globales.FormasMensajes.BarraEstado)

                    xmlCFDI.Detallista_longText(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("tradeItemDescriptionInformationlongText").Value.ToString.Trim)
                    xmlCFDI.Detallista_longText(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                    xmlCFDI.Detallista_invoicedQuantity(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("invoicedQuantity").Value.ToString.Trim, sboConsultaAddenda_02.Fields.Item("unitOfMeasure").Value.ToString.Trim)
                    xmlCFDI.Detallista_invoicedQuantity(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "", "")

                    xmlCFDI.Detallista_grossPrice(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                    xmlCFDI.Detallista_grossPrice(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                    xmlCFDI.Detallista_Amount(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("grossPrice").Value.ToString.Trim)
                    xmlCFDI.Detallista_Amount(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                    xmlCFDI.Detallista_netPrice(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                    xmlCFDI.Detallista_netPrice(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                    xmlCFDI.Detallista_Amount2(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("netPrice").Value.ToString.Trim)
                    xmlCFDI.Detallista_Amount2(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                    xmlCFDI.Detallista_totalLineAmount(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                    xmlCFDI.Detallista_totalLineAmount(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                    xmlCFDI.Detallista_grossAmount(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                    xmlCFDI.Detallista_grossAmount(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                    xmlCFDI.Detallista_Amount3(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("totalLineAmountGrossAmount").Value.ToString.Trim)
                    xmlCFDI.Detallista_Amount3(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                    xmlCFDI.Detallista_netAmount(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                    xmlCFDI.Detallista_netAmount(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                    xmlCFDI.Detallista_Amount4(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("totalLineAmountNetAmount").Value.ToString.Trim)
                    xmlCFDI.Detallista_Amount4(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")





                    sboConsultaAddenda_02.MoveNext()
                Next

                xmlCFDI.Detallista_totalAmount(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                xmlCFDI.Detallista_totalAmount(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                xmlCFDI.Detallista_Amount5(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("DocTotal").Value.ToString.Trim)
                xmlCFDI.Detallista_Amount5(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                xmlCFDI.Detallista_TotalAllowanceCharge(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                xmlCFDI.Detallista_TotalAllowanceCharge(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                xmlCFDI.Detallista_specialServicesType2(BXP_ADD_Liverpool.AccionesNodo.Abrir, "AJ")
                xmlCFDI.Detallista_specialServicesType2(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                xmlCFDI.Detallista_Amount6(BXP_ADD_Liverpool.AccionesNodo.Abrir, "0.000000")
                xmlCFDI.Detallista_Amount6(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                xmlCFDI.Detallista(BXP_ADD_Liverpool.AccionesNodo.Cerrar)
                xmlCFDI.Complemento(BXP_ADD_Liverpool.AccionesNodo.Cerrar)
            End If

        Catch ex As Exception

        End Try

        Return xmlCFDI

    End Function



    Public Function integrateAddenda2(ByVal xmlCFDI As BXP.FormatoXML, ByVal iDocEntry As Integer, ByVal sTipo As String) As BXP.FormatoXML
        Try
            Dim Addenda As String = ""

            Dim sboConsultaAddenda As Recordset = Nothing
            Dim sboConsultaAddenda_01 As Recordset = Nothing
            Dim sboConsultaAddenda_02 As Recordset = Nothing

            Dim sQuery As SupportLayer.ST.ConsultaSQL

            sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_Addenda.sql")

            sQuery.Value = sQuery.Value.Replace("@1", iDocEntry.ToString)

            sboConsultaAddenda = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
            sboConsultaAddenda.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

            sboConsultaAddenda.MoveFirst()

            Dim DocEntryDocAct As String = sboConsultaAddenda.Fields.Item("DocEntry").Value.ToString.Trim

            Addenda = sboConsultaAddenda.Fields.Item("U_BXP_Addenda").Value.ToString.Trim

            If Addenda = "LIV" Then

                sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_Addenda_01.sql")

                sQuery.Value = sQuery.Value.Replace("@TO", sTipo)
                sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                sboConsultaAddenda_01 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                sboConsultaAddenda_01.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                sboConsultaAddenda_01.MoveFirst()

                Funciones.Genericas.MostrarMensaje("Addenda 1", Variables.Globales.FormasMensajes.BarraEstado)

                sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_Addenda_02.sql")

                Funciones.Genericas.MostrarMensaje("Addenda 2", Variables.Globales.FormasMensajes.BarraEstado)

                sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                Funciones.Genericas.MostrarMensaje("Addenda 3", Variables.Globales.FormasMensajes.BarraEstado)

                sboConsultaAddenda_02 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                sboConsultaAddenda_02.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                sboConsultaAddenda_02.MoveFirst()

                Funciones.Genericas.MostrarMensaje("Addenda 4 " + sboConsultaAddenda_02.RecordCount.ToString, Variables.Globales.FormasMensajes.BarraEstado)

                xmlCFDI.Complemento(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                xmlCFDI.ComplementoDetallista()

                xmlCFDI.Detallista(BXP_ADD_Liverpool.AccionesNodo.Abrir)

                xmlCFDI.Detallista_requestForPaymentIdentification(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                xmlCFDI.Detallista_requestForPaymentIdentification(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                'RFPI_EntityType

                xmlCFDI.Detallista_entityType(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda.Fields.Item("RFPI_EntityType").Value.ToString.Trim)
                xmlCFDI.Detallista_entityType(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                Funciones.Genericas.MostrarMensaje("ZZZCode - " + sboConsultaAddenda_01.Fields.Item("ZZZCode").Value.ToString.Trim, Variables.Globales.FormasMensajes.BarraEstado)
                Funciones.Genericas.MostrarMensaje("Monto - " + sboConsultaAddenda_01.Fields.Item("Monto").Value.ToString.Trim, Variables.Globales.FormasMensajes.BarraEstado)
                Funciones.Genericas.MostrarMensaje("ZZZCode - " + sboConsultaAddenda_01.Fields.Item("OrdenDeCompra").Value.ToString.Trim, Variables.Globales.FormasMensajes.BarraEstado)
                Funciones.Genericas.MostrarMensaje("ZZZCode - " + sboConsultaAddenda_01.Fields.Item("FechaOrdenDeCompra").Value.ToString.Trim, Variables.Globales.FormasMensajes.BarraEstado)

                xmlCFDI.Detallista_specialInstruction(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("ZZZCode").Value.ToString.Trim)
                xmlCFDI.Detallista_specialInstruction(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                xmlCFDI.Detallista_text(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("Monto").Value.ToString.Trim)
                xmlCFDI.Detallista_text(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                Funciones.Genericas.MostrarMensaje("Addenda - 0", Variables.Globales.FormasMensajes.BarraEstado)

                xmlCFDI.Detallista_orderIdentification(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                xmlCFDI.Detallista_orderIdentification(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                Funciones.Genericas.MostrarMensaje("Addenda - 1", Variables.Globales.FormasMensajes.BarraEstado)

                xmlCFDI.Detallista_referenceIdentification(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("OrdenDeCompra").Value.ToString.Trim)
                xmlCFDI.Detallista_referenceIdentification(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                Funciones.Genericas.MostrarMensaje("Addenda - 2", Variables.Globales.FormasMensajes.BarraEstado)

                'xmlCFDI.Detallista_ReferenceDate(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("FechaOrdenDeCompra").Value.ToString.Trim)
                'xmlCFDI.Detallista_ReferenceDate(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                xmlCFDI.Detallista_AdditionalInformation(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                xmlCFDI.Detallista_AdditionalInformation(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                xmlCFDI.Detallista_referenceIdentification2(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("NumeroRemision").Value.ToString.Trim)
                xmlCFDI.Detallista_referenceIdentification2(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                xmlCFDI.Detallista_DeliveryNote(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                xmlCFDI.Detallista_DeliveryNote(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                xmlCFDI.Detallista_referenceIdentification3(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("ContraRecibo").Value.ToString.Trim)
                xmlCFDI.Detallista_referenceIdentification3(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                'xmlCFDI.Detallista_ReferenceDate3(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("FechaContraRecibo").Value.ToString.Trim)
                'xmlCFDI.Detallista_ReferenceDate3(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                xmlCFDI.Detallista_buyer(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                xmlCFDI.Detallista_buyer(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                Funciones.Genericas.MostrarMensaje("Addenda - 3", Variables.Globales.FormasMensajes.BarraEstado)

                xmlCFDI.Detallista_gln(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("U_EAN_Receptor").Value.ToString.Trim)
                xmlCFDI.Detallista_gln(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                Funciones.Genericas.MostrarMensaje("Addenda - 4", Variables.Globales.FormasMensajes.BarraEstado)

                xmlCFDI.Detallista_seller(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                xmlCFDI.Detallista_seller(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                Funciones.Genericas.MostrarMensaje("Addenda - 5", Variables.Globales.FormasMensajes.BarraEstado)

                xmlCFDI.Detallista_gln2(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("U_EAN_Proveedor").Value.ToString.Trim)
                xmlCFDI.Detallista_gln2(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                Funciones.Genericas.MostrarMensaje("Addenda - 6", Variables.Globales.FormasMensajes.BarraEstado)

                xmlCFDI.Detallista_alternatePartyIdentification2(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("U_ID_PROVEEDOR").Value.ToString.Trim)
                xmlCFDI.Detallista_alternatePartyIdentification2(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                'Funciones.Genericas.MostrarMensaje("Addenda - 7", Variables.Globales.FormasMensajes.BarraEstado)

                'xmlCFDI.Detallista_allowanceCharge(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                'xmlCFDI.Detallista_allowanceCharge(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                'Funciones.Genericas.MostrarMensaje("Addenda - 8", Variables.Globales.FormasMensajes.BarraEstado)

                'xmlCFDI.Detallista_specialServicesType(BXP_ADD_Liverpool.AccionesNodo.Abrir, "AJ")
                'xmlCFDI.Detallista_specialServicesType(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                'Funciones.Genericas.MostrarMensaje("Addenda - 9", Variables.Globales.FormasMensajes.BarraEstado)

                'xmlCFDI.Detallista_monetaryAmountOrPercentage(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                'xmlCFDI.Detallista_monetaryAmountOrPercentage(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                'Funciones.Genericas.MostrarMensaje("Addenda - 10", Variables.Globales.FormasMensajes.BarraEstado)

                'xmlCFDI.Detallista_rate(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                'xmlCFDI.Detallista_rate(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                'Funciones.Genericas.MostrarMensaje("Addenda - 11", Variables.Globales.FormasMensajes.BarraEstado)

                'xmlCFDI.Detallista_percentage(BXP_ADD_Liverpool.AccionesNodo.Abrir, CDbl(sboConsultaAddenda_01.Fields.Item("DiscPrcnt").Value.ToString.Trim))
                'xmlCFDI.Detallista_percentage(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                'Funciones.Genericas.MostrarMensaje("Addenda - 12", Variables.Globales.FormasMensajes.BarraEstado)

                'sboConsultaAddenda_02.MoveFirst()

                'Funciones.Genericas.MostrarMensaje("Addenda - 13 - " + sboConsultaAddenda_02.RecordCount.ToString, Variables.Globales.FormasMensajes.BarraEstado)

                'For iIndiceAddenda = 0 To sboConsultaAddenda_02.RecordCount - 1

                '    Funciones.Genericas.MostrarMensaje("Addenda - 14", Variables.Globales.FormasMensajes.BarraEstado)

                '    xmlCFDI.Detallista_lineItem(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("lineItemSimpleInvoiceLineItemType").Value.ToString.Trim, sboConsultaAddenda_02.Fields.Item("VisOrder").Value.ToString.Trim)
                '    xmlCFDI.Detallista_lineItem(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "", "")

                '    Funciones.Genericas.MostrarMensaje("Addenda - 15", Variables.Globales.FormasMensajes.BarraEstado)

                '    xmlCFDI.Detallista_tradeItemIdentification(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                '    xmlCFDI.Detallista_tradeItemIdentification(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                '    Funciones.Genericas.MostrarMensaje("Addenda - 16", Variables.Globales.FormasMensajes.BarraEstado)

                '    xmlCFDI.Detallista_gtin(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("gtin").Value.ToString.Trim)
                '    xmlCFDI.Detallista_gtin(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                '    Funciones.Genericas.MostrarMensaje("Addenda - 17", Variables.Globales.FormasMensajes.BarraEstado)

                '    xmlCFDI.Detallista_alternateTradeItemIdentification(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("gtin").Value.ToString.Trim, sboConsultaAddenda_02.Fields.Item("alternateTradeItemIdentificationtype").Value.ToString.Trim)
                '    xmlCFDI.Detallista_alternateTradeItemIdentification(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "", "")

                '    Funciones.Genericas.MostrarMensaje("Addenda - 18", Variables.Globales.FormasMensajes.BarraEstado)

                '    xmlCFDI.Detallista_tradeItemDescriptionInformation(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                '    xmlCFDI.Detallista_tradeItemDescriptionInformation(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                '    Funciones.Genericas.MostrarMensaje("Addenda - 19", Variables.Globales.FormasMensajes.BarraEstado)

                '    xmlCFDI.Detallista_longText(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("tradeItemDescriptionInformationlongText").Value.ToString.Trim)
                '    xmlCFDI.Detallista_longText(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                '    xmlCFDI.Detallista_invoicedQuantity(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("invoicedQuantity").Value.ToString.Trim, sboConsultaAddenda_02.Fields.Item("unitOfMeasure").Value.ToString.Trim)
                '    xmlCFDI.Detallista_invoicedQuantity(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "", "")

                '    xmlCFDI.Detallista_grossPrice(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                '    xmlCFDI.Detallista_grossPrice(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                '    xmlCFDI.Detallista_Amount(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("grossPrice").Value.ToString.Trim)
                '    xmlCFDI.Detallista_Amount(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                '    xmlCFDI.Detallista_netPrice(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                '    xmlCFDI.Detallista_netPrice(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                '    xmlCFDI.Detallista_Amount2(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("netPrice").Value.ToString.Trim)
                '    xmlCFDI.Detallista_Amount2(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                '    xmlCFDI.Detallista_totalLineAmount(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                '    xmlCFDI.Detallista_totalLineAmount(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                '    xmlCFDI.Detallista_grossAmount(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                '    xmlCFDI.Detallista_grossAmount(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                '    xmlCFDI.Detallista_Amount3(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("totalLineAmountGrossAmount").Value.ToString.Trim)
                '    xmlCFDI.Detallista_Amount3(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                '    xmlCFDI.Detallista_netAmount(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                '    xmlCFDI.Detallista_netAmount(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                '    xmlCFDI.Detallista_Amount4(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("totalLineAmountNetAmount").Value.ToString.Trim)
                '    xmlCFDI.Detallista_Amount4(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")





                '    sboConsultaAddenda_02.MoveNext()
                'Next

                'xmlCFDI.Detallista_totalAmount(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                'xmlCFDI.Detallista_totalAmount(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                'xmlCFDI.Detallista_Amount5(BXP_ADD_Liverpool.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("DocTotal").Value.ToString.Trim)
                'xmlCFDI.Detallista_Amount5(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                'xmlCFDI.Detallista_TotalAllowanceCharge(BXP_ADD_Liverpool.AccionesNodo.Abrir)
                'xmlCFDI.Detallista_TotalAllowanceCharge(BXP_ADD_Liverpool.AccionesNodo.Cerrar)

                'xmlCFDI.Detallista_specialServicesType2(BXP_ADD_Liverpool.AccionesNodo.Abrir, "AJ")
                'xmlCFDI.Detallista_specialServicesType2(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                'xmlCFDI.Detallista_Amount6(BXP_ADD_Liverpool.AccionesNodo.Abrir, "0.000000")
                'xmlCFDI.Detallista_Amount6(BXP_ADD_Liverpool.AccionesNodo.Cerrar, "")

                xmlCFDI.Detallista(BXP_ADD_Liverpool.AccionesNodo.Cerrar)
                xmlCFDI.Complemento(BXP_ADD_Liverpool.AccionesNodo.Cerrar)
            End If

        Catch ex As Exception

        End Try

        Return xmlCFDI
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

        Xresultado = XlcRetorno.ToString.TrimEnd.ToUpper & " " & XlnFraccion.ToString.TrimStart & "/100 " & XMoneda
        '"MIL SETECIENTOS SESENTA 88/100 M.N."
        Return Xresultado
    End Function

End Class


