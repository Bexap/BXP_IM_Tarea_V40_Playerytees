Imports System.IO
Imports SAPbobsCOM
Imports SAPbouiCOM
Imports System.Xml
Imports System.Text
Imports System.Reflection

Public Class BXP_COM_CIL

    Public Enum AccionesNodo
        Abrir = 0
        Cerrar = 1
    End Enum

    Public Function integrateComplement(ByVal xmlCFDI As BXP.FormatoXML, ByVal sDoc As String, ByVal iDocEntry As Integer) As BXP.FormatoXML
        Try
            Dim Addenda As String = ""

            Dim sboConsultaAddenda As Recordset = Nothing
            Dim sboConsultaAddenda_01 As Recordset = Nothing
            Dim sboConsultaAddenda_02 As Recordset = Nothing
            Dim sboConsultaAddenda_03 As Recordset = Nothing

            Dim sQuery As String

            Select Case Variables.Globales.DI_API.DbServerType
                Case BoDataServerTypes.dst_HANADB
                    sQuery = Funciones.Genericas.LeerEmbebido("BXP_Hana_ObtenerCFDI_COM_ImpuestosLocales.sql")
                Case Else
                    sQuery = String.Empty   'Agregar consulta SQL
            End Select

            sQuery = sQuery.Replace("@TO", sDoc.ToString.Trim)
            sQuery = sQuery.Replace("@1", iDocEntry.ToString.Trim)



            Funciones.Genericas.MostrarMensaje("integrateComplement Impuestos Locales " + iDocEntry.ToString, Variables.Globales.FormasMensajes.BarraEstado)

            sboConsultaAddenda = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
            sboConsultaAddenda.DoQuery(sQuery)

            sboConsultaAddenda.MoveFirst()

            If sboConsultaAddenda.RecordCount > 0 Then

                Funciones.Genericas.MostrarMensaje("integrateComplement Impuestos Locales 1 ", Variables.Globales.FormasMensajes.BarraEstado)

                xmlCFDI.Complemento(BXP_COM_CIL.AccionesNodo.Abrir)
                Funciones.Genericas.MostrarMensaje("integrateComplement Impuestos Locales 2 ", Variables.Globales.FormasMensajes.BarraEstado)
                xmlCFDI.ComplementoImpuestosLocales()
                Funciones.Genericas.MostrarMensaje("integrateComplement Impuestos Locales 4 ", Variables.Globales.FormasMensajes.BarraEstado)
                xmlCFDI.ImpuestosLocales(BXP_COM_CIL.AccionesNodo.Abrir,
                                         0,
                                         sboConsultaAddenda.Fields.Item("Importe").Value.ToString.Trim)
                xmlCFDI.ImpuestosLocales_TrasladosLocales(BXP_COM_CIL.AccionesNodo.Abrir,
                                                          sboConsultaAddenda.Fields.Item("DesImpuesto").Value.ToString.Trim,
                                                          sboConsultaAddenda.Fields.Item("Importe").Value.ToString.Trim,
                                                          sboConsultaAddenda.Fields.Item("TasaCuota").Value.ToString.Trim)


                xmlCFDI.ImpuestosLocales_TrasladosLocales(BXP_COM_CIL.AccionesNodo.Cerrar, "", "", "")
                Funciones.Genericas.MostrarMensaje("integrateComplement Impuestos Locales 5 ", Variables.Globales.FormasMensajes.BarraEstado)

                xmlCFDI.ImpuestosLocales(BXP_COM_CIL.AccionesNodo.Cerrar, "", "")
                Funciones.Genericas.MostrarMensaje("integrateComplement Impuestos Locales 6 ", Variables.Globales.FormasMensajes.BarraEstado)
                xmlCFDI.Complemento(BXP_COM_CIL.AccionesNodo.Cerrar)
                Funciones.Genericas.MostrarMensaje("integrateComplement Impuestos Locales 7 ", Variables.Globales.FormasMensajes.BarraEstado)

            End If

        Catch ex As Exception
            Funciones.Genericas.MostrarMensaje("Timbrando Error - " + ex.Message, Variables.Globales.FormasMensajes.BarraEstado)

        End Try

        Return xmlCFDI
    End Function




End Class

