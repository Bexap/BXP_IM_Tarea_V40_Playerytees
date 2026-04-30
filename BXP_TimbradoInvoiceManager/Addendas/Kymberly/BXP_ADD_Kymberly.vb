Imports System.IO
Imports SAPbobsCOM
Imports SAPbouiCOM
Imports System.Xml
Imports System.Text
Imports System.Reflection
Imports SupportSAP

Public Class BXP_ADD_Kymberly

    Public Enum AccionesNodo
        Abrir = 0
        Cerrar = 1
    End Enum

    Public Function integrateAddenda(ByVal xmlCFDI As BXP.FormatoXML, ByVal iDocEntry As Integer, ByVal Serie As String, ByVal Folio As String) As BXP.FormatoXML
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

            If Addenda = "KYM" Then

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


                xmlCFDI.Addenda(BXP_ADD_Kymberly.AccionesNodo.Abrir)
                xmlCFDI.Addenda(BXP_ADD_Kymberly.AccionesNodo.Cerrar)

                xmlCFDI.Addenda_Kymberly_requestForPayment(BXP_ADD_Kymberly.AccionesNodo.Abrir)
                xmlCFDI.Addenda_Kymberly_requestForPayment(BXP_ADD_Kymberly.AccionesNodo.Cerrar)

                xmlCFDI.Addenda_Kymberly_requestForPaymentIdentification(BXP_ADD_Kymberly.AccionesNodo.Abrir)
                xmlCFDI.Addenda_Kymberly_requestForPaymentIdentification(BXP_ADD_Kymberly.AccionesNodo.Cerrar)

                xmlCFDI.Addenda_Kymberly_entityType(BXP_ADD_Kymberly.AccionesNodo.Abrir, "INVOICE")
                xmlCFDI.Addenda_Kymberly_entityType(BXP_ADD_Kymberly.AccionesNodo.Cerrar, "")

                xmlCFDI.Addenda_Kymberly_uniqueCreatorIdentification(BXP_ADD_Kymberly.AccionesNodo.Abrir, Serie + Folio)
                xmlCFDI.Addenda_Kymberly_uniqueCreatorIdentification(BXP_ADD_Kymberly.AccionesNodo.Cerrar, "")

                xmlCFDI.Addenda_Kymberly_specialInstruction(BXP_ADD_Kymberly.AccionesNodo.Abrir)
                xmlCFDI.Addenda_Kymberly_specialInstruction(BXP_ADD_Kymberly.AccionesNodo.Cerrar)

                xmlCFDI.Addenda_Kymberly_text(BXP_ADD_Kymberly.AccionesNodo.Abrir, "DNET")
                xmlCFDI.Addenda_Kymberly_text(BXP_ADD_Kymberly.AccionesNodo.Cerrar, "")

                xmlCFDI.Addenda_Kymberly_AdditionalInformation(BXP_ADD_Kymberly.AccionesNodo.Abrir)
                xmlCFDI.Addenda_Kymberly_AdditionalInformation(BXP_ADD_Kymberly.AccionesNodo.Cerrar)

                xmlCFDI.Addenda_Kymberly_referenceIdentification(BXP_ADD_Kymberly.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("NumAtCard").Value.ToString.Trim)
                xmlCFDI.Addenda_Kymberly_referenceIdentification(BXP_ADD_Kymberly.AccionesNodo.Cerrar, "")

                xmlCFDI.Addenda_Kymberly_seller(BXP_ADD_Kymberly.AccionesNodo.Abrir)
                xmlCFDI.Addenda_Kymberly_seller(BXP_ADD_Kymberly.AccionesNodo.Cerrar)

                xmlCFDI.Addenda_Kymberly_alternatePartyIdentification(BXP_ADD_Kymberly.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("GlblLocNum").Value.ToString.Trim)
                xmlCFDI.Addenda_Kymberly_alternatePartyIdentification(BXP_ADD_Kymberly.AccionesNodo.Cerrar, "")

                xmlCFDI.Addenda_Kymberly_paymentTerms(BXP_ADD_Kymberly.AccionesNodo.Abrir)
                xmlCFDI.Addenda_Kymberly_paymentTerms(BXP_ADD_Kymberly.AccionesNodo.Cerrar)

                xmlCFDI.Addenda_Kymberly_netPayment(BXP_ADD_Kymberly.AccionesNodo.Abrir)
                xmlCFDI.Addenda_Kymberly_netPayment(BXP_ADD_Kymberly.AccionesNodo.Cerrar)

                xmlCFDI.Addenda_Kymberly_paymentTimePeriod(BXP_ADD_Kymberly.AccionesNodo.Abrir)
                xmlCFDI.Addenda_Kymberly_paymentTimePeriod(BXP_ADD_Kymberly.AccionesNodo.Cerrar)

                xmlCFDI.Addenda_Kymberly_timePeriodDue(BXP_ADD_Kymberly.AccionesNodo.Abrir)
                xmlCFDI.Addenda_Kymberly_timePeriodDue(BXP_ADD_Kymberly.AccionesNodo.Cerrar)

                xmlCFDI.Addenda_Kymberly_timePeriodDue_value(BXP_ADD_Kymberly.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("ExtraDays").Value.ToString.Trim)
                xmlCFDI.Addenda_Kymberly_timePeriodDue_value(BXP_ADD_Kymberly.AccionesNodo.Cerrar, "")

                xmlCFDI.Addenda_Kymberly_shipmentDetail(BXP_ADD_Kymberly.AccionesNodo.Abrir, " ")
                xmlCFDI.Addenda_Kymberly_shipmentDetail(BXP_ADD_Kymberly.AccionesNodo.Cerrar, "")

                For iIndiceAddenda = 0 To sboConsultaAddenda_02.RecordCount - 1

                    xmlCFDI.Addenda_Kymberly_lineItem(BXP_ADD_Kymberly.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("lineItemSimpleInvoiceLineItemType").Value.ToString.Trim, sboConsultaAddenda_02.Fields.Item("VisOrder").Value.ToString.Trim)
                    xmlCFDI.Addenda_Kymberly_lineItem(BXP_ADD_Kymberly.AccionesNodo.Cerrar, "", "")

                    xmlCFDI.Addenda_Kymberly_lineItem_tradeItemIdentification(BXP_ADD_Kymberly.AccionesNodo.Abrir)
                    xmlCFDI.Addenda_Kymberly_lineItem_tradeItemIdentification(BXP_ADD_Kymberly.AccionesNodo.Cerrar)

                    xmlCFDI.Addenda_Kymberly_lineItem_tradeItemIdentification_gtin(BXP_ADD_Kymberly.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("gtin").Value.ToString.Trim)
                    xmlCFDI.Addenda_Kymberly_lineItem_tradeItemIdentification_gtin(BXP_ADD_Kymberly.AccionesNodo.Cerrar, "")

                    xmlCFDI.Addenda_Kymberly_lineItem_alternateTradeItemIdentification(BXP_ADD_Kymberly.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("alternateTradeItemIdentificationtype").Value.ToString.Trim, sboConsultaAddenda_02.Fields.Item("gtin").Value.ToString.Trim)
                    xmlCFDI.Addenda_Kymberly_lineItem_alternateTradeItemIdentification(BXP_ADD_Kymberly.AccionesNodo.Cerrar, "", "")

                    xmlCFDI.Addenda_Kymberly_tradeItemDescriptionInformation(BXP_ADD_Kymberly.AccionesNodo.Abrir)
                    xmlCFDI.Addenda_Kymberly_tradeItemDescriptionInformation(BXP_ADD_Kymberly.AccionesNodo.Cerrar)

                    xmlCFDI.Addenda_Kymberly_longText(BXP_ADD_Kymberly.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("Dscription").Value.ToString.Trim)
                    xmlCFDI.Addenda_Kymberly_longText(BXP_ADD_Kymberly.AccionesNodo.Cerrar, "")

                    xmlCFDI.Addenda_Kymberly_lineItem_invoicedQuantity(BXP_ADD_Kymberly.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("unitOfMeasure").Value.ToString.Trim, sboConsultaAddenda_02.Fields.Item("invoicedQuantity").Value.ToString.Trim)
                    xmlCFDI.Addenda_Kymberly_lineItem_invoicedQuantity(BXP_ADD_Kymberly.AccionesNodo.Cerrar, "", "")

                    xmlCFDI.Addenda_Kymberly_grossPrice(BXP_ADD_Kymberly.AccionesNodo.Abrir)
                    xmlCFDI.Addenda_Kymberly_grossPrice(BXP_ADD_Kymberly.AccionesNodo.Cerrar)

                    xmlCFDI.Addenda_Kymberly_Amount(BXP_ADD_Kymberly.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("grossPrice").Value.ToString.Trim)
                    xmlCFDI.Addenda_Kymberly_Amount(BXP_ADD_Kymberly.AccionesNodo.Cerrar, "")

                    xmlCFDI.Addenda_Kymberly_AdditionalInformation2(BXP_ADD_Kymberly.AccionesNodo.Abrir)
                    xmlCFDI.Addenda_Kymberly_AdditionalInformation2(BXP_ADD_Kymberly.AccionesNodo.Cerrar)

                    xmlCFDI.Addenda_Kymberly_referenceIdentification2(BXP_ADD_Kymberly.AccionesNodo.Abrir, "")
                    xmlCFDI.Addenda_Kymberly_referenceIdentification2(BXP_ADD_Kymberly.AccionesNodo.Cerrar, "")

                    xmlCFDI.Addenda_Kymberly_totalLineAmount(BXP_ADD_Kymberly.AccionesNodo.Abrir)
                    xmlCFDI.Addenda_Kymberly_totalLineAmount(BXP_ADD_Kymberly.AccionesNodo.Cerrar)

                    xmlCFDI.Addenda_Kymberly_grossAmount(BXP_ADD_Kymberly.AccionesNodo.Abrir)
                    xmlCFDI.Addenda_Kymberly_grossAmount(BXP_ADD_Kymberly.AccionesNodo.Cerrar)

                    xmlCFDI.Addenda_Kymberly_Amount2(BXP_ADD_Kymberly.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("LineTotal").Value.ToString.Trim)
                    xmlCFDI.Addenda_Kymberly_Amount2(BXP_ADD_Kymberly.AccionesNodo.Cerrar, "")

                Next

                xmlCFDI.Addenda_Kymberly_baseAmount(BXP_ADD_Kymberly.AccionesNodo.Abrir)
                xmlCFDI.Addenda_Kymberly_baseAmount(BXP_ADD_Kymberly.AccionesNodo.Cerrar)

                xmlCFDI.Addenda_Kymberly_Amount5(BXP_ADD_Kymberly.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("BaseAmount").Value.ToString.Trim)
                xmlCFDI.Addenda_Kymberly_Amount5(BXP_ADD_Kymberly.AccionesNodo.Cerrar, "")

                xmlCFDI.Addenda_Kymberly_tax(BXP_ADD_Kymberly.AccionesNodo.Abrir)
                xmlCFDI.Addenda_Kymberly_tax(BXP_ADD_Kymberly.AccionesNodo.Cerrar)

                xmlCFDI.Addenda_Kymberly_taxPercentage(BXP_ADD_Kymberly.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("TaxRate").Value.ToString.Trim)
                xmlCFDI.Addenda_Kymberly_taxPercentage(BXP_ADD_Kymberly.AccionesNodo.Cerrar, "")

                xmlCFDI.Addenda_Kymberly_taxAmount(BXP_ADD_Kymberly.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("taxAmount").Value.ToString.Trim)
                xmlCFDI.Addenda_Kymberly_taxAmount(BXP_ADD_Kymberly.AccionesNodo.Cerrar, "")

                xmlCFDI.Addenda_Kymberly_taxCategory(BXP_ADD_Kymberly.AccionesNodo.Abrir, "TRANSFERIDO")
                xmlCFDI.Addenda_Kymberly_taxCategory(BXP_ADD_Kymberly.AccionesNodo.Cerrar, "")

                xmlCFDI.Addenda_Kymberly_payableAmount(BXP_ADD_Kymberly.AccionesNodo.Abrir)
                xmlCFDI.Addenda_Kymberly_payableAmount(BXP_ADD_Kymberly.AccionesNodo.Cerrar)

                xmlCFDI.Addenda_Kymberly_Amount9(BXP_ADD_Kymberly.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("DocTotal").Value.ToString.Trim)
                xmlCFDI.Addenda_Kymberly_Amount9(BXP_ADD_Kymberly.AccionesNodo.Cerrar, "")

            End If

        Catch ex As Exception

        End Try

        Return xmlCFDI
    End Function


End Class
