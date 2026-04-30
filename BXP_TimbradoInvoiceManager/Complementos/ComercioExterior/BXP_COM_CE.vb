Imports System.IO
Imports SAPbobsCOM
Imports SAPbouiCOM
Imports System.Xml
Imports System.Text
Imports System.Reflection
Imports SupportSAP

Public Class BXP_COM_CE

    Public Enum AccionesNodo
        Abrir = 0
        Cerrar = 1
    End Enum

    Public Function integrateComplement(ByVal xmlCFDI As BXP.FormatoXML, ByVal iDocEntry As Integer) As BXP.FormatoXML
        Try
            Dim Addenda As String = ""

            Dim sboConsultaAddenda As Recordset = Nothing
            Dim sboConsultaAddenda_01 As Recordset = Nothing
            Dim sboConsultaAddenda_02 As Recordset = Nothing
            Dim sboConsultaAddenda_02_DES As Recordset = Nothing
            Dim sboConsultaAddenda_03 As Recordset = Nothing

            Dim sboConsultaAddenda_04 As Recordset = Nothing

            Dim sQuery As SupportLayer.ST.ConsultaSQL

            sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_CE.sql")

            sQuery.Value = sQuery.Value.Replace("@1", iDocEntry.ToString)
            Dim Ano As String = Now.Year.ToString()
            Dim Mes As String = Now.Month.ToString()
            Dim Dia As String = Now.Day.ToString()

            If Mes.Length = 1 Then
                Mes = "0" + Mes
            End If

            If Dia.Length = 1 Then
                Dia = "0" + Dia
            End If

            sQuery.Value = sQuery.Value.Replace("@2", Ano + Mes + Dia)

            Funciones.Genericas.MostrarMensaje("integrateComplement " + iDocEntry.ToString, Variables.Globales.FormasMensajes.BarraEstado)

            sboConsultaAddenda = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
            sboConsultaAddenda.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

            sboConsultaAddenda.MoveFirst()

            Dim DocEntryDocAct As String = sboConsultaAddenda.Fields.Item("DocEntry").Value.ToString.Trim

            Addenda = sboConsultaAddenda.Fields.Item("U_BXP_Addenda").Value.ToString.Trim



            If Addenda = "CE1" Then

                xmlCFDI.Complemento(BXP_COM_CE.AccionesNodo.Abrir)
                xmlCFDI.ComplementoComercioExterior()
                xmlCFDI.ComercioExterior(BXP_COM_CE.AccionesNodo.Abrir,
                                         sboConsultaAddenda.Fields.Item("BXP_CERTORIGEN").Value.ToString.Trim,
                                         sboConsultaAddenda.Fields.Item("BXP_INCOTERM").Value.ToString.Trim,
                                         CDbl(sboConsultaAddenda.Fields.Item("DocRate").Value.ToString.Trim).ToString("F4"),
                                         CDbl(sboConsultaAddenda.Fields.Item("DocTotalFC").Value.ToString.Trim).ToString("F2"),
                                         sboConsultaAddenda.Fields.Item("OBS").Value.ToString.Trim)
                xmlCFDI.ComercioExterior_Emisor(BXP_COM_CE.AccionesNodo.Abrir)

                sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_CE_02.sql")

                sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                sboConsultaAddenda_01 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                sboConsultaAddenda_01.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                sboConsultaAddenda_01.MoveFirst()

                sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_CE_02_DES.sql")

                sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                sboConsultaAddenda_02_DES = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                sboConsultaAddenda_02_DES.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                sboConsultaAddenda_02_DES.MoveFirst()

                sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_CE_03.sql")

                sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                sboConsultaAddenda_03 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
                sboConsultaAddenda_03.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                sboConsultaAddenda_03.MoveFirst()


                xmlCFDI.ComercioExterior_Emisor_Domicilio(BXP_COM_CE.AccionesNodo.Abrir,
                                                          sboConsultaAddenda_01.Fields.Item("DFcalle").Value.ToString.Trim,
                                                          sboConsultaAddenda_01.Fields.Item("DFnoExterior").Value.ToString.Trim,
                                                          sboConsultaAddenda_01.Fields.Item("DFnoInterior").Value.ToString.Trim,
                                                          sboConsultaAddenda_01.Fields.Item("DFcolonia").Value.ToString.Trim,
                                                          sboConsultaAddenda_01.Fields.Item("DFlocalidad").Value.ToString.Trim,
                                                          sboConsultaAddenda_01.Fields.Item("DFmunicipio").Value.ToString.Trim,
                                                          sboConsultaAddenda_01.Fields.Item("DFestado").Value.ToString.Trim,
                                                          sboConsultaAddenda_01.Fields.Item("DFpais").Value.ToString.Trim,
                                                          sboConsultaAddenda_01.Fields.Item("DFcodigoPostal").Value.ToString.Trim)
                xmlCFDI.ComercioExterior_Emisor_Domicilio(BXP_COM_CE.AccionesNodo.Cerrar,
                                                          sboConsultaAddenda_01.Fields.Item("DFcalle").Value.ToString.Trim,
                                                          sboConsultaAddenda_01.Fields.Item("DFnoExterior").Value.ToString.Trim,
                                                          sboConsultaAddenda_01.Fields.Item("DFnoInterior").Value.ToString.Trim,
                                                          sboConsultaAddenda_01.Fields.Item("DFcolonia").Value.ToString.Trim,
                                                          sboConsultaAddenda_01.Fields.Item("DFlocalidad").Value.ToString.Trim,
                                                          sboConsultaAddenda_01.Fields.Item("DFmunicipio").Value.ToString.Trim,
                                                          sboConsultaAddenda_01.Fields.Item("DFestado").Value.ToString.Trim,
                                                          sboConsultaAddenda_01.Fields.Item("DFpais").Value.ToString.Trim,
                                                          sboConsultaAddenda_01.Fields.Item("DFcodigoPostal").Value.ToString.Trim)
                xmlCFDI.ComercioExterior_Emisor(BXP_COM_CE.AccionesNodo.Cerrar)

                xmlCFDI.ComercioExterior_Receptor(BXP_COM_CE.AccionesNodo.Abrir, sboConsultaAddenda.Fields.Item("NumRegIdTrib").Value.ToString.Trim)
                xmlCFDI.ComercioExterior_Receptor_Domicilio(BXP_COM_CE.AccionesNodo.Abrir,
                                                          sboConsultaAddenda_03.Fields.Item("StreetB").Value.ToString.Trim,
                                                          sboConsultaAddenda_03.Fields.Item("StreetNoB").Value.ToString.Trim,
                                                          sboConsultaAddenda_03.Fields.Item("BlockB").Value.ToString.Trim,
                                                          sboConsultaAddenda_03.Fields.Item("CityB").Value.ToString.Trim,
                                                          sboConsultaAddenda_03.Fields.Item("CountyB").Value.ToString.Trim,
                                                          sboConsultaAddenda_03.Fields.Item("StateB").Value.ToString.Trim,
                                                          sboConsultaAddenda_03.Fields.Item("CountryB").Value.ToString.Trim,
                                                          sboConsultaAddenda_03.Fields.Item("ZipCodeB").Value.ToString.Trim)

                xmlCFDI.ComercioExterior_Receptor_Domicilio(BXP_COM_CE.AccionesNodo.Cerrar,
                                                          sboConsultaAddenda_01.Fields.Item("DFcalle").Value.ToString.Trim,
                                                          sboConsultaAddenda_01.Fields.Item("DFnoExterior").Value.ToString.Trim,
                                                          sboConsultaAddenda_01.Fields.Item("DFcolonia").Value.ToString.Trim,
                                                          sboConsultaAddenda_01.Fields.Item("DFlocalidad").Value.ToString.Trim,
                                                          sboConsultaAddenda_01.Fields.Item("DFmunicipio").Value.ToString.Trim,
                                                          sboConsultaAddenda_01.Fields.Item("DFestado").Value.ToString.Trim,
                                                          sboConsultaAddenda_01.Fields.Item("DFpais").Value.ToString.Trim,
                                                          sboConsultaAddenda_01.Fields.Item("DFcodigoPostal").Value.ToString.Trim)
                xmlCFDI.ComercioExterior_Receptor(BXP_COM_CE.AccionesNodo.Cerrar, sboConsultaAddenda.Fields.Item("NumRegIdTrib").Value.ToString.Trim)


                If sboConsultaAddenda_02_DES.RecordCount > 0 Then
                    xmlCFDI.ComercioExterior_DirDestinatario(BXP_COM_CE.AccionesNodo.Abrir, sboConsultaAddenda.Fields.Item("NumRegIdTrib").Value.ToString.Trim, sboConsultaAddenda_02_DES.Fields.Item("Name").Value.ToString.Trim)


                    xmlCFDI.ComercioExterior_DirDestinatario_Domicilio(BXP_COM_CE.AccionesNodo.Abrir,
                                                          sboConsultaAddenda_02_DES.Fields.Item("DFcalle").Value.ToString.Trim,
                                                          sboConsultaAddenda_02_DES.Fields.Item("DFnoExterior").Value.ToString.Trim,
                                                          sboConsultaAddenda_02_DES.Fields.Item("DFcolonia").Value.ToString.Trim,
                                                          sboConsultaAddenda_02_DES.Fields.Item("DFlocalidad").Value.ToString.Trim,
                                                          sboConsultaAddenda_02_DES.Fields.Item("DFmunicipio").Value.ToString.Trim,
                                                          sboConsultaAddenda_02_DES.Fields.Item("DFestado").Value.ToString.Trim,
                                                          sboConsultaAddenda_02_DES.Fields.Item("DFpais").Value.ToString.Trim,
                                                          sboConsultaAddenda_02_DES.Fields.Item("DFcodigoPostal").Value.ToString.Trim)

                    xmlCFDI.ComercioExterior_DirDestinatario_Domicilio(BXP_COM_CE.AccionesNodo.Cerrar,
                                                          sboConsultaAddenda_02_DES.Fields.Item("DFcalle").Value.ToString.Trim,
                                                          sboConsultaAddenda_02_DES.Fields.Item("DFnoExterior").Value.ToString.Trim,
                                                          sboConsultaAddenda_02_DES.Fields.Item("DFcolonia").Value.ToString.Trim,
                                                          sboConsultaAddenda_02_DES.Fields.Item("DFlocalidad").Value.ToString.Trim,
                                                          sboConsultaAddenda_02_DES.Fields.Item("DFmunicipio").Value.ToString.Trim,
                                                          sboConsultaAddenda_02_DES.Fields.Item("DFestado").Value.ToString.Trim,
                                                          sboConsultaAddenda_02_DES.Fields.Item("DFpais").Value.ToString.Trim,
                                                          sboConsultaAddenda_02_DES.Fields.Item("DFcodigoPostal").Value.ToString.Trim)


                    xmlCFDI.ComercioExterior_DirDestinatario(BXP_COM_CE.AccionesNodo.Cerrar, sboConsultaAddenda.Fields.Item("NumRegIdTrib").Value.ToString.Trim, sboConsultaAddenda_02_DES.Fields.Item("Name").Value.ToString.Trim)
                End If



                sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_CE_01.sql")

                sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)

                sboConsultaAddenda_02 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                sboConsultaAddenda_02.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                sboConsultaAddenda_02.MoveFirst()

                xmlCFDI.ComercioExterior_Mercancias(BXP_COM_CE.AccionesNodo.Abrir)

                For iIndiceAddenda = 0 To sboConsultaAddenda_02.RecordCount - 1

                    xmlCFDI.ComercioExterior_Mercancias_Mercancia(BXP_COM_CE.AccionesNodo.Abrir,
                                                                  sboConsultaAddenda_02.Fields.Item("NoIdentificacion").Value.ToString.Trim,
                                                                  sboConsultaAddenda_02.Fields.Item("FraccionArancelaria").Value.ToString.Trim,
                                                                  CDbl(sboConsultaAddenda_02.Fields.Item("CantidadAduana").Value.ToString.Trim).ToString("F3"),
                                                                  sboConsultaAddenda_02.Fields.Item("UnidadAduana").Value.ToString.Trim,
                                                                  CDbl(sboConsultaAddenda_02.Fields.Item("ValorUnitarioAduana").Value.ToString.Trim).ToString("F4"),
                                                                  CDbl(sboConsultaAddenda_02.Fields.Item("ValorDolares").Value.ToString.Trim).ToString("F4"))


                    sQuery = Funciones.Genericas.LeerQuery("BXP_ObtenerCFDI_CE_01_1.sql")

                    sQuery.Value = sQuery.Value.Replace("@1", DocEntryDocAct.ToString)
                    sQuery.Value = sQuery.Value.Replace("@2", sboConsultaAddenda_02.Fields.Item("NoIdentificacion").Value.ToString.Trim)
                    sQuery.Value = sQuery.Value.Replace("@3", sboConsultaAddenda_02.Fields.Item("FraccionArancelaria").Value.ToString.Trim)

                    sboConsultaAddenda_04 = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)

                    sboConsultaAddenda_04.EjecutarSQL(sQuery, System.Reflection.MethodBase.GetCurrentMethod.Name)

                    sboConsultaAddenda_04.MoveFirst()

                    For iIndiceAddenda_04 = 0 To sboConsultaAddenda_04.RecordCount - 1

                        xmlCFDI.ComercioExterior_Mercancias_Mercancia_DescripcionesEspecificas(BXP_COM_CE.AccionesNodo.Abrir, sboConsultaAddenda_04.Fields.Item("Marca").Value.ToString.Trim)
                        xmlCFDI.ComercioExterior_Mercancias_Mercancia_DescripcionesEspecificas(BXP_COM_CE.AccionesNodo.Cerrar, sboConsultaAddenda_04.Fields.Item("Marca").Value.ToString.Trim)

                        sboConsultaAddenda_04.MoveNext()
                    Next




                    xmlCFDI.ComercioExterior_Mercancias_Mercancia(BXP_COM_CE.AccionesNodo.Cerrar,
                                                                  sboConsultaAddenda_02.Fields.Item("NoIdentificacion").Value.ToString.Trim,
                                                                  sboConsultaAddenda_02.Fields.Item("FraccionArancelaria").Value.ToString.Trim,
                                                                  sboConsultaAddenda_02.Fields.Item("CantidadAduana").Value.ToString.Trim,
                                                                  sboConsultaAddenda_02.Fields.Item("UnidadAduana").Value.ToString.Trim,
                                                                  sboConsultaAddenda_02.Fields.Item("ValorUnitarioAduana").Value.ToString.Trim,
                                                                  sboConsultaAddenda_02.Fields.Item("ValorDolares").Value.ToString.Trim)

                    sboConsultaAddenda_02.MoveNext()
                Next

                xmlCFDI.ComercioExterior_Mercancias(BXP_COM_CE.AccionesNodo.Cerrar)

                xmlCFDI.ComercioExterior(BXP_COM_CE.AccionesNodo.Cerrar, "", "", "", "", "")
                xmlCFDI.Complemento(BXP_COM_CE.AccionesNodo.Cerrar)

            End If

        Catch ex As Exception
            Funciones.Genericas.MostrarMensaje("Timbrando Error - " + ex.Message, Variables.Globales.FormasMensajes.BarraEstado)

        End Try

        Return xmlCFDI
    End Function


End Class
