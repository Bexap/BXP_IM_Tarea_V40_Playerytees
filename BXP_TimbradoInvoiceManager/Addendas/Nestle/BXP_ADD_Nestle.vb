Imports System.IO
Imports SAPbobsCOM
Imports SAPbouiCOM
Imports System.Xml
Imports System.Text
Imports System.Reflection
Imports SupportSAP

Public Class BXP_ADD_Nestle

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

            If Addenda = "NES" Then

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

                xmlCFDI.Addenda(BXP_ADD_Nestle.AccionesNodo.Abrir)
                xmlCFDI.Addenda(BXP_ADD_Nestle.AccionesNodo.Cerrar)

                xmlCFDI.Addenda_Nestle_general(BXP_ADD_Nestle.AccionesNodo.Abrir)
                xmlCFDI.Addenda_Nestle_general(BXP_ADD_Nestle.AccionesNodo.Cerrar)

                xmlCFDI.Addenda_Nestle_FacturaOriginal(BXP_ADD_Nestle.AccionesNodo.Abrir)
                xmlCFDI.Addenda_Nestle_FacturaOriginal(BXP_ADD_Nestle.AccionesNodo.Cerrar)

                xmlCFDI.Addenda_Nestle_FechaEntrega(BXP_ADD_Nestle.AccionesNodo.Abrir)
                xmlCFDI.Addenda_Nestle_FechaEntrega(BXP_ADD_Nestle.AccionesNodo.Cerrar)

                xmlCFDI.Addenda_Nestle_FechaEnvio(BXP_ADD_Nestle.AccionesNodo.Abrir)
                xmlCFDI.Addenda_Nestle_FechaEnvio(BXP_ADD_Nestle.AccionesNodo.Cerrar)

                xmlCFDI.Addenda_Nestle_FechaVencimiento(BXP_ADD_Nestle.AccionesNodo.Abrir)
                xmlCFDI.Addenda_Nestle_FechaVencimiento(BXP_ADD_Nestle.AccionesNodo.Cerrar)

                xmlCFDI.Addenda_Nestle_OrdenCompra(BXP_ADD_Nestle.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("NumAtCard").Value.ToString.Trim)
                xmlCFDI.Addenda_Nestle_OrdenCompra(BXP_ADD_Nestle.AccionesNodo.Cerrar, "")

                xmlCFDI.Addenda_Nestle_NumCliente(BXP_ADD_Nestle.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("GlblLocNum").Value.ToString.Trim)
                xmlCFDI.Addenda_Nestle_NumCliente(BXP_ADD_Nestle.AccionesNodo.Cerrar, "")

                xmlCFDI.Addenda_Nestle_EnviarNombre(BXP_ADD_Nestle.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("StreetS").Value.ToString.Trim)
                xmlCFDI.Addenda_Nestle_EnviarNombre(BXP_ADD_Nestle.AccionesNodo.Cerrar, "")

                xmlCFDI.Addenda_Nestle_EnviarDireccion1(BXP_ADD_Nestle.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("BlockS").Value.ToString.Trim)
                xmlCFDI.Addenda_Nestle_EnviarDireccion1(BXP_ADD_Nestle.AccionesNodo.Cerrar, "")

                xmlCFDI.Addenda_Nestle_EnviarDireccion2(BXP_ADD_Nestle.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("CityS").Value.ToString.Trim)
                xmlCFDI.Addenda_Nestle_EnviarDireccion2(BXP_ADD_Nestle.AccionesNodo.Cerrar, "")

                xmlCFDI.Addenda_Nestle_EnviarCiudad(BXP_ADD_Nestle.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("CountyS").Value.ToString.Trim)
                xmlCFDI.Addenda_Nestle_EnviarCiudad(BXP_ADD_Nestle.AccionesNodo.Cerrar, "")

                xmlCFDI.Addenda_Nestle_EnviarEstado(BXP_ADD_Nestle.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("StateS").Value.ToString.Trim)
                xmlCFDI.Addenda_Nestle_EnviarEstado(BXP_ADD_Nestle.AccionesNodo.Cerrar, "")

                xmlCFDI.Addenda_Nestle_EnviarCP(BXP_ADD_Nestle.AccionesNodo.Abrir, sboConsultaAddenda_01.Fields.Item("ZipCodeS").Value.ToString.Trim)
                xmlCFDI.Addenda_Nestle_EnviarCP(BXP_ADD_Nestle.AccionesNodo.Cerrar, "")

                xmlCFDI.Addenda_Nestle_DetalleLineaFactura(BXP_ADD_Nestle.AccionesNodo.Abrir)
                xmlCFDI.Addenda_Nestle_DetalleLineaFactura(BXP_ADD_Nestle.AccionesNodo.Cerrar)

                xmlCFDI.Addenda_Nestle_Detalle(BXP_ADD_Nestle.AccionesNodo.Abrir)
                xmlCFDI.Addenda_Nestle_Detalle(BXP_ADD_Nestle.AccionesNodo.Cerrar)

                xmlCFDI.Addenda_Nestle_OrdenCompraLinea(BXP_ADD_Nestle.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("VisOrder").Value.ToString.Trim)
                xmlCFDI.Addenda_Nestle_OrdenCompraLinea(BXP_ADD_Nestle.AccionesNodo.Cerrar, "")

                xmlCFDI.Addenda_Nestle_OrdenCompra2(BXP_ADD_Nestle.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("U_BXP_OC").Value.ToString.Trim)
                xmlCFDI.Addenda_Nestle_OrdenCompra2(BXP_ADD_Nestle.AccionesNodo.Cerrar, "")

                xmlCFDI.Addenda_Nestle_CodigoProducto(BXP_ADD_Nestle.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("ItemCode").Value.ToString.Trim)
                xmlCFDI.Addenda_Nestle_CodigoProducto(BXP_ADD_Nestle.AccionesNodo.Cerrar, "")

                xmlCFDI.Addenda_Nestle_DescripcionProducto(BXP_ADD_Nestle.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("Dscription").Value.ToString.Trim)
                xmlCFDI.Addenda_Nestle_DescripcionProducto(BXP_ADD_Nestle.AccionesNodo.Cerrar, "")

                xmlCFDI.Addenda_Nestle_PrecioUnitario(BXP_ADD_Nestle.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("Price").Value.ToString.Trim)
                xmlCFDI.Addenda_Nestle_PrecioUnitario(BXP_ADD_Nestle.AccionesNodo.Cerrar, "")

                xmlCFDI.Addenda_Nestle_Cantidad(BXP_ADD_Nestle.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("Quantity").Value.ToString.Trim)
                xmlCFDI.Addenda_Nestle_Cantidad(BXP_ADD_Nestle.AccionesNodo.Cerrar, "")

                xmlCFDI.Addenda_Nestle_NumeroGR(BXP_ADD_Nestle.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("U_BXP_ARTAD").Value.ToString.Trim)
                xmlCFDI.Addenda_Nestle_NumeroGR(BXP_ADD_Nestle.AccionesNodo.Cerrar, "")

                xmlCFDI.Addenda_Nestle_LineaImpuesto(BXP_ADD_Nestle.AccionesNodo.Abrir, "")
                xmlCFDI.Addenda_Nestle_LineaImpuesto(BXP_ADD_Nestle.AccionesNodo.Cerrar, "")

                xmlCFDI.Addenda_Nestle_MontoTotal(BXP_ADD_Nestle.AccionesNodo.Abrir, sboConsultaAddenda_02.Fields.Item("LineTotal").Value.ToString.Trim)
                xmlCFDI.Addenda_Nestle_MontoTotal(BXP_ADD_Nestle.AccionesNodo.Cerrar, "")

                xmlCFDI.Addenda_Nestle_RailTruck(BXP_ADD_Nestle.AccionesNodo.Abrir, "")
                xmlCFDI.Addenda_Nestle_RailTruck(BXP_ADD_Nestle.AccionesNodo.Cerrar, "")

                xmlCFDI.Addenda_Nestle_Comentarios(BXP_ADD_Nestle.AccionesNodo.Abrir, "")
                xmlCFDI.Addenda_Nestle_Comentarios(BXP_ADD_Nestle.AccionesNodo.Cerrar, "")

            End If

        Catch ex As Exception
            Funciones.Genericas.MostrarMensaje("Addenda Nestle " + ex.Message, Variables.Globales.FormasMensajes.BarraEstado)
        End Try

        Return xmlCFDI
    End Function


End Class
