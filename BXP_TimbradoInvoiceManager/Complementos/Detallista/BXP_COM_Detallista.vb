Imports System.IO
Imports SAPbobsCOM
Imports SAPbouiCOM
Imports System.Xml
Imports System.Text
Imports System.Reflection
Imports SupportSAP

Public Class BXP_COM_Detallista

    Public Enum AccionesNodo
        Abrir = 0
        Cerrar = 1
    End Enum

    Public Function integrateComplement(ByVal xmlCFDI As BXP.FormatoXML, ByVal iDocEntry As Integer, ByVal sTipo As String) As BXP.FormatoXML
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

            If Addenda = "SUB" Then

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



                    sboConsultaAddenda_02.MoveNext()
                Next

                xmlCFDI.Detallista(BXP_ADD_Liverpool.AccionesNodo.Cerrar)
                xmlCFDI.Complemento(BXP_ADD_Liverpool.AccionesNodo.Cerrar)
            End If

        Catch ex As Exception

        End Try

        Return xmlCFDI
    End Function


End Class
