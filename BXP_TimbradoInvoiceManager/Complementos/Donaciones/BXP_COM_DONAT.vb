Imports System.IO
Imports SAPbobsCOM
Imports SAPbouiCOM
Imports System.Xml
Imports System.Text
Imports System.Reflection

Public Class BXP_COM_DONAT

    Public Enum AccionesNodo
        Abrir = 0
        Cerrar = 1
    End Enum

    Public Function integrateComplement(ByVal xmlCFDI As BXP.FormatoXML, ByVal sDoc As String, ByVal iDocEntry As Integer) As BXP.FormatoXML
        Try
            Funciones.Genericas.MostrarMensaje("integrateComplement Donatarias  1", Variables.Globales.FormasMensajes.BarraEstado)

            Dim Addenda As String = ""

            Funciones.Genericas.MostrarMensaje("integrateComplement Donatarias  2", Variables.Globales.FormasMensajes.BarraEstado)

            Dim sboConsultaAddenda As Recordset = Nothing
            Dim sboConsultaAddenda_01 As Recordset = Nothing
            Dim sboConsultaAddenda_02 As Recordset = Nothing
            Dim sboConsultaAddenda_03 As Recordset = Nothing

            Funciones.Genericas.MostrarMensaje("integrateComplement Donatarias  3", Variables.Globales.FormasMensajes.BarraEstado)

            Dim sQuery As String

            Funciones.Genericas.MostrarMensaje("integrateComplement Donatarias  4", Variables.Globales.FormasMensajes.BarraEstado)

            Select Case Variables.Globales.DI_API.DbServerType
                Case BoDataServerTypes.dst_HANADB
                    Funciones.Genericas.MostrarMensaje("integrateComplement Donatarias  5", Variables.Globales.FormasMensajes.BarraEstado)
                    sQuery = Funciones.Genericas.LeerEmbebido("BXP_Hana_ObtenerCFDI_COM_Donatarias.sql")
                Case Else
                    sQuery = String.Empty   'Agregar consulta SQL
            End Select

            Funciones.Genericas.MostrarMensaje("integrateComplement Donatarias  6", Variables.Globales.FormasMensajes.BarraEstado)

            sQuery = sQuery.Replace("@TO", sDoc.ToString.Trim)
            Funciones.Genericas.MostrarMensaje("integrateComplement Donatarias  7", Variables.Globales.FormasMensajes.BarraEstado)
            sQuery = sQuery.Replace("@1", iDocEntry.ToString.Trim)
            Funciones.Genericas.MostrarMensaje("integrateComplement Donatarias  8", Variables.Globales.FormasMensajes.BarraEstado)




            Funciones.Genericas.MostrarMensaje("integrateComplement Donatarias  " + iDocEntry.ToString, Variables.Globales.FormasMensajes.BarraEstado)

            Funciones.Genericas.MostrarMensaje("integrateComplement Donatarias  sQuery" + sQuery, Variables.Globales.FormasMensajes.BarraEstado)

            sboConsultaAddenda = Variables.Globales.DI_API.GetBusinessObject(BoObjectTypes.BoRecordset)
            sboConsultaAddenda.DoQuery(sQuery)

            sboConsultaAddenda.MoveFirst()

            If sboConsultaAddenda.RecordCount > 0 Then

                Funciones.Genericas.MostrarMensaje("integrateComplement Donatarias 1 ", Variables.Globales.FormasMensajes.BarraEstado)

                xmlCFDI.Complemento(BXP_COM_CIL.AccionesNodo.Abrir)
                Funciones.Genericas.MostrarMensaje("integrateComplement Donatarias 2 ", Variables.Globales.FormasMensajes.BarraEstado)
                xmlCFDI.ComplementoDonatarias()
                Funciones.Genericas.MostrarMensaje("integrateComplement Donatarias 4 ", Variables.Globales.FormasMensajes.BarraEstado)
                xmlCFDI.Donatarias(BXP_COM_CIL.AccionesNodo.Abrir,
                                         sboConsultaAddenda.Fields.Item("U_BXP_CDON_NOAU").Value.ToString.Trim,
                                         sboConsultaAddenda.Fields.Item("U_BXP_CDON_FEAU").Value.ToString.Trim,
                                         sboConsultaAddenda.Fields.Item("U_BXP_CDON_LEYE").Value.ToString.Trim)

                Funciones.Genericas.MostrarMensaje("integrateComplement Donatarias 5 ", Variables.Globales.FormasMensajes.BarraEstado)

                xmlCFDI.Donatarias(BXP_COM_CIL.AccionesNodo.Cerrar, "", "", "")
                Funciones.Genericas.MostrarMensaje("integrateComplement Donatarias 6 ", Variables.Globales.FormasMensajes.BarraEstado)
                xmlCFDI.Complemento(BXP_COM_CIL.AccionesNodo.Cerrar)
                Funciones.Genericas.MostrarMensaje("integrateComplement Donatarias 7 ", Variables.Globales.FormasMensajes.BarraEstado)

            End If

        Catch ex As Exception
            Funciones.Genericas.MostrarMensaje("Timbrando Error - " + ex.Message, Variables.Globales.FormasMensajes.BarraEstado)

        End Try

        Return xmlCFDI
    End Function

End Class
