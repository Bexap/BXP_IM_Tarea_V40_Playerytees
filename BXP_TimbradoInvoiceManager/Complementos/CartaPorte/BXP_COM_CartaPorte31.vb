Imports System.IO
Imports SAPbobsCOM
Imports SAPbouiCOM
Imports System.Xml
Imports System.Text
Imports SupportSAP

Public Class BXP_COM_CartaPorte31

    Public Enum AccionesNodo
        Abrir = 0
        Cerrar = 1
    End Enum

    Private Function ActualizaDatosTimbradoCFDI(ByVal iDocEntryCFDI As String, ByVal IdCCP As String) As Boolean
        Dim sboServicioCmpn As CompanyService = Nothing
        Dim sboServicioGnrl As GeneralService = Nothing
        Dim sboData As GeneralData = Nothing
        Dim sboParametrosGnrls As GeneralDataParams = Nothing

        Try
            Funciones.Genericas.MostrarMensaje("Guardando datos CP en UDO CFDI...", Variables.Globales.FormasMensajes.BarraEstado)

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
                'Actualizamos el registro IdCCP
                sboData.SetProperty("U_BXP_INM_ICCP", IdCCP)
                sboServicioGnrl.Update(sboData)
            Else
                Throw New Exception("Ocurrió un error al obtener el registro del CFDI, contacte a desarrollo")
            End If


            Return True
        Catch ex As Exception
            'If sError = String.Empty Then
            '    sError = String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
            'Else
            '    sError = String.Format("{0} - {1}: {2}", sError, MethodBase.GetCurrentMethod.Name.Trim, ex.Message)
            'End If

            Return False
        Finally
            Funciones.Genericas.LiberaObjeto(sboServicioCmpn)
            Funciones.Genericas.LiberaObjeto(sboServicioGnrl)
            Funciones.Genericas.LiberaObjeto(sboData)
            Funciones.Genericas.LiberaObjeto(sboParametrosGnrls)
        End Try
    End Function

    Public Function integrateComplement(ByVal xmlCFDI As BXP.FormatoXML, ByVal iDocEntry As Integer, ByVal sTipoDoc As String) As BXP.FormatoXML
        Try

            Dim sboConsultaAddenda As Recordset = Nothing
            Dim sboConsultaAddenda_00 As Recordset = Nothing
            Dim sboConsultaAddenda_01 As Recordset = Nothing
            Dim sboConsultaAddenda_02 As Recordset = Nothing
            Dim sboConsultaAddenda_03 As Recordset = Nothing
            Dim sboConsultaAddenda_04 As Recordset = Nothing
            Dim sboConsultaAddenda_05 As Recordset = Nothing
            'Dim sboConsultaAddenda_06 As Recordset = Nothing

            Dim sQuery As SupportLayer.ST.ConsultaSQL

            Funciones.Genericas.MostrarMensaje("Generando CP...", Variables.Globales.FormasMensajes.BarraEstado)

            Funciones.Genericas.MostrarMensaje("Generando CP... iDocEntry " + iDocEntry.ToString, Variables.Globales.FormasMensajes.BarraEstado)

            sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_CP.sql")

            sQuery.Value = sQuery.Value.Replace("@1", iDocEntry.ToString)

            sboConsultaAddenda = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
            sboConsultaAddenda.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

            sboConsultaAddenda.MoveFirst()

            Dim DocEntryDocAct As String = sboConsultaAddenda.Fields.Item("DocEntryOrigen").Value.ToString.Trim

            Funciones.Genericas.MostrarMensaje("Generando CP... DocEntryDocAct " + DocEntryDocAct, Variables.Globales.FormasMensajes.BarraEstado)

            Dim IdCCP As String = Guid.NewGuid().ToString
            IdCCP = "CCC" + Mid(IdCCP.ToString, 4, 36)

            ActualizaDatosTimbradoCFDI(iDocEntry.ToString, IdCCP)

            sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_CP_00.sql")

            sQuery.Value = sQuery.Value.Replace("@TO", sTipoDoc)
            sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

            sboConsultaAddenda_00 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

            sboConsultaAddenda_00.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

            sboConsultaAddenda_00.MoveFirst()

            Funciones.Genericas.MostrarMensaje("CP sQuery 00 " + sQuery.Value, Variables.Globales.FormasMensajes.BarraEstado)

            Funciones.Genericas.MostrarMensaje("CP U_BXP_CP " + sboConsultaAddenda_00.Fields.Item("U_BXP_CP").Value.ToString.Trim, Variables.Globales.FormasMensajes.BarraEstado)

            If sboConsultaAddenda_00.Fields.Item("U_BXP_CP").Value.ToString.Trim = "Y" Then
                Funciones.Genericas.MostrarMensaje("CP 1 ", Variables.Globales.FormasMensajes.BarraEstado)
                sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_CP_01.sql")

                sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)
                sQuery.Value = sQuery.Value.Replace("@TO", sTipoDoc)

                sboConsultaAddenda_01 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                sboConsultaAddenda_01.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                sboConsultaAddenda_01.MoveFirst()

                Funciones.Genericas.MostrarMensaje("Generando CP01", Variables.Globales.FormasMensajes.BarraEstado)

                Funciones.Genericas.MostrarMensaje("CP 2 ", Variables.Globales.FormasMensajes.BarraEstado)

                sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_CP_02.sql")

                sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)
                sQuery.Value = sQuery.Value.Replace("@TO", sTipoDoc)

                sboConsultaAddenda_02 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                sboConsultaAddenda_02.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                sboConsultaAddenda_02.MoveFirst()

                Funciones.Genericas.MostrarMensaje("Generando CP02", Variables.Globales.FormasMensajes.BarraEstado)

                xmlCFDI.Complemento(BXP_COM_CartaPorte.AccionesNodo.Abrir)
                xmlCFDI.ComplementoCartaPorte(sboConsultaAddenda_02.Fields.Item("U_CPDistanciaRecorridaD").Value.ToString.Trim, IdCCP.ToString.Trim)
                xmlCFDI.CartaPorte(BXP_COM_CartaPorte.AccionesNodo.Abrir)

                xmlCFDI.CartaPorte_Ubicaciones(BXP_COM_CartaPorte.AccionesNodo.Abrir)

                xmlCFDI.CartaPorte_UbicacionO(BXP_COM_CartaPorte.AccionesNodo.Abrir,
                                              sboConsultaAddenda_01.Fields.Item("TipoUbicacion").Value.ToString.Trim,
                                              sboConsultaAddenda_01.Fields.Item("TaxIdNum").Value.ToString.Trim,
                                              sboConsultaAddenda_01.Fields.Item("CompnyName").Value.ToString.Trim,
                                              sboConsultaAddenda_01.Fields.Item("U_CPFechaHoraSalida").Value.ToString.Trim,
                                              "")

                Funciones.Genericas.MostrarMensaje("Generando CP03", Variables.Globales.FormasMensajes.BarraEstado)

                xmlCFDI.CartaPorte_Domicilio(BXP_COM_CartaPorte.AccionesNodo.Abrir,
                                             sboConsultaAddenda_01.Fields.Item("Street").Value.ToString.Trim,
                                             sboConsultaAddenda_01.Fields.Item("StreetNo").Value.ToString.Trim,
                                             sboConsultaAddenda_01.Fields.Item("U_CPLocalidad").Value.ToString.Trim,
                                             sboConsultaAddenda_01.Fields.Item("U_CPColonia").Value.ToString.Trim,
                                             sboConsultaAddenda_01.Fields.Item("U_CPMunicipio").Value.ToString.Trim,
                                             sboConsultaAddenda_01.Fields.Item("State").Value.ToString.Trim,
                                             sboConsultaAddenda_01.Fields.Item("Country").Value.ToString.Trim,
                                             sboConsultaAddenda_01.Fields.Item("ZipCode").Value.ToString.Trim)

                Funciones.Genericas.MostrarMensaje("Generando CP04", Variables.Globales.FormasMensajes.BarraEstado)

                xmlCFDI.CartaPorte_Domicilio(BXP_COM_CartaPorte.AccionesNodo.Cerrar, "", "", "", "", "", "", "", "")

                xmlCFDI.CartaPorte_UbicacionO(BXP_COM_CartaPorte.AccionesNodo.Cerrar, "", "", "", "", "")

                xmlCFDI.CartaPorte_Ubicacion(BXP_COM_CartaPorte.AccionesNodo.Abrir,
                                              sboConsultaAddenda_02.Fields.Item("TipoUbicacion").Value.ToString.Trim,
                                              sboConsultaAddenda_02.Fields.Item("LicTradNum").Value.ToString.Trim,
                                              sboConsultaAddenda_02.Fields.Item("CardName").Value.ToString.Trim,
                                              sboConsultaAddenda_02.Fields.Item("U_CPFechaHoraLlegada").Value.ToString.Trim,
                                              sboConsultaAddenda_02.Fields.Item("U_CPDistanciaRecorridaD").Value.ToString.Trim)

                Funciones.Genericas.MostrarMensaje("Generando CP05", Variables.Globales.FormasMensajes.BarraEstado)

                xmlCFDI.CartaPorte_Domicilio(BXP_COM_CartaPorte.AccionesNodo.Abrir,
                                             sboConsultaAddenda_02.Fields.Item("Street").Value.ToString.Trim,
                                             sboConsultaAddenda_02.Fields.Item("StreetNo").Value.ToString.Trim,
                                             sboConsultaAddenda_02.Fields.Item("U_CPLocalidad").Value.ToString.Trim,
                                             sboConsultaAddenda_02.Fields.Item("U_CPColonia").Value.ToString.Trim,
                                             sboConsultaAddenda_02.Fields.Item("U_CPMunicipio").Value.ToString.Trim,
                                             sboConsultaAddenda_02.Fields.Item("State").Value.ToString.Trim,
                                             sboConsultaAddenda_02.Fields.Item("Country").Value.ToString.Trim,
                                             sboConsultaAddenda_02.Fields.Item("ZipCode").Value.ToString.Trim)

                Funciones.Genericas.MostrarMensaje("Generando CP06", Variables.Globales.FormasMensajes.BarraEstado)

                xmlCFDI.CartaPorte_Domicilio(BXP_COM_CartaPorte.AccionesNodo.Cerrar, "", "", "", "", "", "", "", "")

                xmlCFDI.CartaPorte_Ubicacion(BXP_COM_CartaPorte.AccionesNodo.Cerrar, "", "", "", "", "")

                xmlCFDI.CartaPorte_Ubicaciones(BXP_COM_CartaPorte.AccionesNodo.Cerrar)

                sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_CP_03.sql")

                sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)
                sQuery.Value = sQuery.Value.Replace("@TO", sTipoDoc)

                sboConsultaAddenda_03 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                sboConsultaAddenda_03.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                sboConsultaAddenda_03.MoveFirst()

                xmlCFDI.CartaPorte_Mercancias(BXP_COM_CartaPorte.AccionesNodo.Abrir,
                                              sboConsultaAddenda_03.Fields.Item("PesoBruto").Value.ToString.Trim,
                                              sboConsultaAddenda_03.Fields.Item("UnidadPeso").Value.ToString.Trim,
                                              sboConsultaAddenda_03.Fields.Item("VisOrder").Value.ToString.Trim)

                Funciones.Genericas.MostrarMensaje("Generando CP07", Variables.Globales.FormasMensajes.BarraEstado)

                sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_CP_04.sql")

                sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)
                sQuery.Value = sQuery.Value.Replace("@TO", sTipoDoc)

                sboConsultaAddenda_04 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                sboConsultaAddenda_04.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                sboConsultaAddenda_04.MoveFirst()

                For iIndiceAddenda = 0 To sboConsultaAddenda_04.RecordCount - 1
                    xmlCFDI.CartaPorte_Mercancia(BXP_COM_CartaPorte.AccionesNodo.Abrir,
                                                 sboConsultaAddenda_04.Fields.Item("ClavePoS").Value.ToString.Trim,
                                                 sboConsultaAddenda_04.Fields.Item("Descripcion").Value.ToString.Trim,
                                                 sboConsultaAddenda_04.Fields.Item("Cantidad").Value.ToString.Trim,
                                                 sboConsultaAddenda_04.Fields.Item("CodUnidad").Value.ToString.Trim,
                                                 sboConsultaAddenda_04.Fields.Item("DesUnidad").Value.ToString.Trim,
                                                 sboConsultaAddenda_04.Fields.Item("Weight1").Value.ToString.Trim,
                                                 "",
                                                 "",
                                                 "",
                                                 "",
                                                 "")
                    xmlCFDI.CartaPorte_Mercancia(BXP_COM_CartaPorte.AccionesNodo.Cerrar, "", "", "", "", "", "", "", "", "", "", "")

                    sboConsultaAddenda_04.MoveNext()
                Next

                Funciones.Genericas.MostrarMensaje("Generando CP08", Variables.Globales.FormasMensajes.BarraEstado)

                sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_CP_05.sql")

                sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)
                sQuery.Value = sQuery.Value.Replace("@TO", sTipoDoc)

                sboConsultaAddenda_05 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                sboConsultaAddenda_05.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                sboConsultaAddenda_05.MoveFirst()

                xmlCFDI.CartaPorte_Autotransporte(BXP_COM_CartaPorte.AccionesNodo.Abrir,
                                                  sboConsultaAddenda_05.Fields.Item("U_PermSCT").Value.ToString.Trim,
                                                  sboConsultaAddenda_05.Fields.Item("U_NumPermisoSCT").Value.ToString.Trim)

                xmlCFDI.CartaPorte_IdentificacionVehicular(BXP_COM_CartaPorte.AccionesNodo.Abrir,
                                                  sboConsultaAddenda_05.Fields.Item("U_ConfigVehicular").Value.ToString.Trim,
                                                  sboConsultaAddenda_05.Fields.Item("U_Placas").Value.ToString.Trim,
                                                  sboConsultaAddenda_05.Fields.Item("U_AnioModeloVM").Value.ToString.Trim,
                                                  sboConsultaAddenda_05.Fields.Item("U_BXP_CP_PESOBV").Value.ToString.Trim)
                xmlCFDI.CartaPorte_IdentificacionVehicular(BXP_COM_CartaPorte.AccionesNodo.Cerrar, "", "", "", "")

                xmlCFDI.CartaPorte_Seguros(BXP_COM_CartaPorte.AccionesNodo.Abrir,
                                                  sboConsultaAddenda_05.Fields.Item("U_NombreAseg").Value.ToString.Trim,
                                                  sboConsultaAddenda_05.Fields.Item("U_NumPolizaSeg").Value.ToString.Trim)
                xmlCFDI.CartaPorte_Seguros(BXP_COM_CartaPorte.AccionesNodo.Cerrar, "", "")

                If Not String.IsNullOrEmpty(sboConsultaAddenda_05.Fields.Item("U_BXP_TipoRemolque").Value.ToString.Trim) Then
                    xmlCFDI.CartaPorte_Remolques(BXP_COM_CartaPorte.AccionesNodo.Abrir)
                    xmlCFDI.CartaPorte_Remolque(BXP_COM_CartaPorte.AccionesNodo.Abrir,
                    sboConsultaAddenda_05.Fields.Item("U_BXP_TipoRemolque").Value.ToString.Trim,
                    sboConsultaAddenda_05.Fields.Item("U_BXP_PlacaRemolque").Value.ToString.Trim)
                    xmlCFDI.CartaPorte_Remolque(BXP_COM_CartaPorte.AccionesNodo.Cerrar, "", "")
                    xmlCFDI.CartaPorte_Remolques(BXP_COM_CartaPorte.AccionesNodo.Cerrar)
                End If



                xmlCFDI.CartaPorte_Autotransporte(BXP_COM_CartaPorte.AccionesNodo.Cerrar, "", "")

                xmlCFDI.CartaPorte_Mercancias(BXP_COM_CartaPorte.AccionesNodo.Cerrar, "", "", "")

                xmlCFDI.CartaPorte_FiguraTransporte(BXP_COM_CartaPorte.AccionesNodo.Abrir)

                xmlCFDI.CartaPorte_TiposFigura(BXP_COM_CartaPorte.AccionesNodo.Abrir,
                                               sboConsultaAddenda_05.Fields.Item("U_CveTransporte").Value.ToString.Trim,
                                               sboConsultaAddenda_05.Fields.Item("U_RFCOperador").Value.ToString.Trim,
                                               sboConsultaAddenda_05.Fields.Item("U_NumLicencia").Value.ToString.Trim,
                                               sboConsultaAddenda_05.Fields.Item("U_NombreOperador").Value.ToString.Trim)

                'If sboConsultaAddenda_05.Fields.Item("U_CveTransporte").Value.ToString.Trim = "03" Or sboConsultaAddenda_05.Fields.Item("U_CveTransporte").Value.ToString.Trim = "02" Then
                '    xmlCFDI.CartaPorte_PartesTransporte(BXP_COM_CartaPorte.AccionesNodo.Abrir,
                '                                        sboConsultaAddenda_05.Fields.Item("U_BXP_PARTETRANSPORTE").Value.ToString.Trim)
                '    xmlCFDI.CartaPorte_PartesTransporte(BXP_COM_CartaPorte.AccionesNodo.Cerrar,
                '                                        "")
                'End If

                xmlCFDI.CartaPorte_TiposFigura(BXP_COM_CartaPorte.AccionesNodo.Cerrar, "", "", "", "")

                xmlCFDI.CartaPorte_FiguraTransporte(BXP_COM_CartaPorte.AccionesNodo.Cerrar)

                xmlCFDI.CartaPorte(BXP_COM_CartaPorte.AccionesNodo.Cerrar)
                xmlCFDI.Complemento(BXP_COM_CartaPorte.AccionesNodo.Cerrar)

                Funciones.Genericas.MostrarMensaje("Generando CP09", Variables.Globales.FormasMensajes.BarraEstado)
            End If

        Catch ex As Exception
            Funciones.Genericas.MostrarMensaje("Generando Error - " + ex.Message, Variables.Globales.FormasMensajes.BarraEstado)
        End Try

        Return xmlCFDI
    End Function


End Class
