Imports System.Xml
Imports System.Reflection

Namespace BXP
    Public Class FormatoXML
#Region "Atributos"
        Private xmlCFDI As XmlDocument
        Private ndComprobante As XmlNode
        Private ndInformacionGlobal As XmlNode
        Private ndCFDIRelacionados As XmlNode
        Private ndCfdiRelacionado As XmlNode
        Private ndEmisor As XmlNode
        Private ndReceptor As XmlNode
        Private ndConceptos As XmlNode
        Private ndConcepto As XmlNode
        Private ndImpuestos As XmlNode
        Private ndTraslados As XmlNode
        Private ndTraslado As XmlNode
        Private ndRetenciones As XmlNode
        Private ndRetencion As XmlNode
        Private ndAcuentaTerceros As XmlNode
        Private ndInformacionAduanera As XmlNode
        Private ndCuentaPredial As XmlNode
        Private ndComplementoConcepto As XmlNode
        Private ndParte As XmlNode
        Private ndInformacionAduanera_Parte As XmlNode
        Private ndImpuestos_Totales As XmlNode
        Private ndRetenciones_Totales As XmlNode
        Private ndRetencion_Totales As XmlNode
        Private ndTraslados_Totales As XmlNode
        Private ndTraslado_Totales As XmlNode
        Private ndComplemento As XmlNode

        'Complemento de pagos
        Private xmlComplementoPagos As XmlDocument

        Private xmlComplementoComercioExterior As XmlDocument
        Private ndComercioExterior As XmlNode

        Private ndComercioExterior_Emisor As XmlNode
        Private ndComercioExterior_Emisor_Domicilio As XmlNode
        Private ndComercioExterior_Receptor As XmlNode
        Private ndComercioExterior_Receptor_Domicilio As XmlNode

        Private ndComercioExterior_Destinatario As XmlNode
        Private ndComercioExterior_Destinatario_Domicilio As XmlNode

        Private ndComercioExterior_Mercancias As XmlNode
        Private ndComercioExterior_Mercancias_Mercancia As XmlNode
        Private ndComercioExterior_Mercancias_Mercancia_DescripcionesEspecificas As XmlNode



        Private xmlComplementoCartaPorte As XmlDocument
        Private xmlComplementoDetallista As XmlDocument

        Private ndCartaPorte As XmlNode

        Private ndUbicaciones As XmlNode
        Private ndUbicacion As XmlNode
        Private ndDomicilio As XmlNode

        Private ndMercancias As XmlNode
        Private ndMercancia As XmlNode

        Private ndAutotransporte As XmlNode
        Private ndIdentificacionVehicular As XmlNode
        Private ndSeguros As XmlNode

        Private ndFiguraTransporte As XmlNode
        Private ndTiposFigura As XmlNode
        'Ubicaciones

        Private ndPagos As XmlNode
        Private ndTotales As XmlNode
        Private ndPago As XmlNode
        Private ndDoctoRelacionado As XmlNode
        Private ndImpuestosDR As XmlNode
        Private ndRetencionesDR As XmlNode
        Private ndRetencionDR As XmlNode
        Private ndTrasladosDR As XmlNode
        Private ndTrasladoDR As XmlNode
        Private ndImpuestosP As XmlNode
        Private ndRetencionesP As XmlNode
        Private ndRetencionP As XmlNode
        Private ndTrasladosP As XmlNode
        Private ndTrasladoP As XmlNode


        Private ndDetallistas As XmlNode
        Private ndrequestForPaymentIdentification As XmlNode
        Private ndDetallista As XmlNode
        Private ndentityType As XmlNode

        Private ndspecialInstruction As XmlNode
        Private ndorderIdentification As XmlNode

        Private ndrequestForPayment As XmlNode
        Private ndreferenceIdentification As XmlNode
        Private ndReferenceDate As XmlNode

        Private ndAdditionalInformation As XmlNode
        Private ndreferenceIdentification2 As XmlNode

        Private ndText As XmlNode

        Private ndDeliveryNote As XmlNode

        Private ndreferenceIdentification3 As XmlNode
        Private ndReferenceDate3 As XmlNode

        Private ndbuyer As XmlNode

        Private ndgln As XmlNode

        Private ndseller As XmlNode

        Private ndgln2 As XmlNode
        Private ndalternatePartyIdentification2 As XmlNode

        Private ndallowanceCharge As XmlNode
        Private ndspecialServicesType As XmlNode

        Private ndmonetaryAmountOrPercentage As XmlNode

        Private ndrate As XmlNode
        Private ndpercentage As XmlNode

        Private ndlineItem As XmlNode
        Private ndtradeItemIdentification As XmlNode
        Private ndgtin As XmlNode
        Private ndalternateTradeItemIdentification As XmlNode
        Private ndtradeItemDescriptionInformation As XmlNode

        Private ndlongText As XmlNode
        Private ndinvoicedQuantity As XmlNode

        Private ndgrossPrice As XmlNode
        Private ndAmount As XmlNode

        Private ndnetPrice As XmlNode
        Private ndAmount2 As XmlNode

        Private ndtotalLineAmount As XmlNode
        Private ndgrossAmount As XmlNode
        Private ndAmount3 As XmlNode

        Private ndnetAmount As XmlNode
        Private ndAmount4 As XmlNode

        Private ndtotalAmount As XmlNode
        Private ndAmount5 As XmlNode

        Private ndTotalAllowanceCharge As XmlNode
        Private ndspecialServicesType2 As XmlNode
        Private ndAmount6 As XmlNode

        Private nduniqueCreatorIdentification As XmlNode
        Private ndalternatePartyIdentification As XmlNode
        Private ndpaymentTerms As XmlNode
        Private ndnetPayment As XmlNode
        Private ndpaymentTimePeriod As XmlNode
        Private ndtimePeriodDue As XmlNode
        Private ndvalue As XmlNode
        Private ndshipmentDetail As XmlNode

        Private ndAdditionalInformation2 As XmlNode
        Private ndbaseAmount As XmlNode
        Private ndtax As XmlNode
        Private ndtaxPercentage As XmlNode
        Private ndtaxAmount As XmlNode
        Private ndtaxCategory As XmlNode
        Private ndpayableAmount As XmlNode
        Private ndAmount9 As XmlNode

        Private ndKgeneral As XmlNode

        Private ndKFacturaOriginal As XmlNode
        Private ndKFechaEntrega As XmlNode
        Private ndKFechaEnvio As XmlNode
        Private ndKFechaVencimiento As XmlNode
        Private ndKOrdenCompra As XmlNode
        Private ndKNumClienteOB10 As XmlNode
        Private ndKEnviarNombre As XmlNode
        Private ndKEnviarDireccion1 As XmlNode
        Private ndKEnviarDireccion2 As XmlNode
        Private ndKEnviarCiudad As XmlNode
        Private ndKEnviarEstado As XmlNode
        Private ndKEnviarCP As XmlNode

        Private ndKDetalleLineaFactura As XmlNode
        Private ndKDetalle As XmlNode


        Private ndKOrdenCompraLinea As XmlNode
        Private ndKOrdenCompra2 As XmlNode
        Private ndKCodigoProducto As XmlNode
        Private ndKDescripcionProducto As XmlNode
        Private ndKPrecioUnitario As XmlNode
        Private ndKCantidad As XmlNode
        Private ndKNumeroGR As XmlNode
        Private ndKLineaImpuesto As XmlNode
        Private ndKMontoTotal As XmlNode
        Private ndKRailTruck As XmlNode
        Private ndKComentarios As XmlNode

        Private ndRemolques As XmlNode
        Private ndRemolque As XmlNode

        Private ndParteTransporte As XmlNode


        Private xmlComplementoImpuestosLocales As XmlDocument
        Private ndImpuestosLocales As XmlNode
        Private ndImpuestosLocales_TrasladosLocales As XmlNode

        Private xmlComplementoDonatarias As XmlDocument
        Private ndDonatarias As XmlNode
        'xmlComplementoImpuestosLocales


        Public Enum AccionesNodo
            Abrir = 0
            Cerrar = 1
        End Enum

        Public Enum TiposCampo
            Texto = 0
            Numerico = 1
            Entero = 2
        End Enum
#End Region

#Region "Constructor"
        Protected Friend Sub New()
            Try
                xmlCFDI = New XmlDocument

                xmlCFDI.LoadXml(Funciones.Genericas.LeerEmbebido("BaseCFDI40.xml"))
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
            End Try
        End Sub

        Protected Friend Sub New(ByVal CP As String)
            Try
                xmlCFDI = New XmlDocument

                xmlCFDI.LoadXml(Funciones.Genericas.LeerEmbebido("BaseCFDI40_CP_31.xml"))
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
            End Try
        End Sub
#End Region

#Region "Métodos"
        Protected Friend Function Comprobante(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndComprobante = xmlCFDI.DocumentElement
                    Case AccionesNodo.Cerrar
                        'No hace nada
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function InformacionGlobal(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndInformacionGlobal = xmlCFDI.CreateElement("cfdi", "InformacionGlobal", "http://www.sat.gob.mx/cfd/4")
                    Case AccionesNodo.Cerrar
                        ndComprobante.AppendChild(ndInformacionGlobal)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function CfdiRelacionados(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndCFDIRelacionados = xmlCFDI.CreateElement("cfdi", "CfdiRelacionados", "http://www.sat.gob.mx/cfd/4")
                    Case AccionesNodo.Cerrar
                        ndComprobante.AppendChild(ndCFDIRelacionados)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function CfdiRelacionado(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndCfdiRelacionado = xmlCFDI.CreateElement("cfdi", "CfdiRelacionado", "http://www.sat.gob.mx/cfd/4")
                    Case AccionesNodo.Cerrar
                        ndCFDIRelacionados.AppendChild(ndCfdiRelacionado)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Emisor(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndEmisor = xmlCFDI.CreateElement("cfdi", "Emisor", "http://www.sat.gob.mx/cfd/4")
                    Case AccionesNodo.Cerrar
                        ndComprobante.AppendChild(ndEmisor)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Receptor(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndReceptor = xmlCFDI.CreateElement("cfdi", "Receptor", "http://www.sat.gob.mx/cfd/4")
                    Case AccionesNodo.Cerrar
                        ndComprobante.AppendChild(ndReceptor)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Conceptos(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndConceptos = xmlCFDI.CreateElement("cfdi", "Conceptos", "http://www.sat.gob.mx/cfd/4")
                    Case AccionesNodo.Cerrar
                        ndComprobante.AppendChild(ndConceptos)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Concepto(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndConcepto = xmlCFDI.CreateElement("cfdi", "Concepto", "http://www.sat.gob.mx/cfd/4")
                    Case AccionesNodo.Cerrar
                        ndConceptos.AppendChild(ndConcepto)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Impuestos(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndImpuestos = xmlCFDI.CreateElement("cfdi", "Impuestos", "http://www.sat.gob.mx/cfd/4")
                    Case AccionesNodo.Cerrar
                        ndConcepto.AppendChild(ndImpuestos)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function



        Protected Friend Function Traslados(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndTraslados = xmlCFDI.CreateElement("cfdi", "Traslados", "http://www.sat.gob.mx/cfd/4")
                    Case AccionesNodo.Cerrar
                        ndImpuestos.AppendChild(ndTraslados)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Traslado(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndTraslado = xmlCFDI.CreateElement("cfdi", "Traslado", "http://www.sat.gob.mx/cfd/4")
                    Case AccionesNodo.Cerrar
                        ndTraslados.AppendChild(ndTraslado)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Retenciones(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndRetenciones = xmlCFDI.CreateElement("cfdi", "Retenciones", "http://www.sat.gob.mx/cfd/4")
                    Case AccionesNodo.Cerrar
                        ndImpuestos.AppendChild(ndRetenciones)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Retencion(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndRetencion = xmlCFDI.CreateElement("cfdi", "Retencion", "http://www.sat.gob.mx/cfd/4")
                    Case AccionesNodo.Cerrar
                        ndRetenciones.AppendChild(ndRetencion)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function ACuentaTerceros(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndAcuentaTerceros = xmlCFDI.CreateElement("cfdi", "ACuentaTerceros", "http://www.sat.gob.mx/cfd/4")
                    Case AccionesNodo.Cerrar
                        ndConcepto.AppendChild(ndAcuentaTerceros)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function InformacionAduanera(ByVal eAccion As AccionesNodo, ByVal NumeroPedimento As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndInformacionAduanera = xmlCFDI.CreateElement("cfdi", "InformacionAduanera", "http://www.sat.gob.mx/cfd/4")

                        Dim atParametroAtributo As XmlAttribute

                        atParametroAtributo = xmlCFDI.CreateAttribute("NumeroPedimento")
                        atParametroAtributo.Value = NumeroPedimento

                        ndInformacionAduanera.Attributes.Append(atParametroAtributo)

                    Case AccionesNodo.Cerrar
                        ndConcepto.AppendChild(ndInformacionAduanera)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function



        Protected Friend Function InformacionAduaneraKit(ByVal eAccion As AccionesNodo, ByVal NumeroPedimento As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndInformacionAduanera = xmlCFDI.CreateElement("cfdi", "InformacionAduanera", "http://www.sat.gob.mx/cfd/4")

                        Dim atParametroAtributo As XmlAttribute

                        atParametroAtributo = xmlCFDI.CreateAttribute("NumeroPedimento")
                        atParametroAtributo.Value = NumeroPedimento

                        ndInformacionAduanera.Attributes.Append(atParametroAtributo)

                    Case AccionesNodo.Cerrar
                        ndParte.AppendChild(ndInformacionAduanera)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function



        Protected Friend Function CuentaPredial(ByVal eAccion As AccionesNodo, ByVal Numero As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndCuentaPredial = xmlCFDI.CreateElement("cfdi", "CuentaPredial", "http://www.sat.gob.mx/cfd/4")

                        Dim attr1 As XmlAttribute = Nothing
                        attr1 = xmlCFDI.CreateAttribute("Numero")
                        attr1.Value = Numero
                        ndCuentaPredial.Attributes.Append(attr1)

                    Case AccionesNodo.Cerrar
                        ndConcepto.AppendChild(ndCuentaPredial)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function ComplementoConcepto(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndComplementoConcepto = xmlCFDI.CreateElement("cfdi", "ComplementoConcepto", "http://www.sat.gob.mx/cfd/4")
                    Case AccionesNodo.Cerrar
                        ndConcepto.AppendChild(ndComplementoConcepto)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Parte(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndParte = xmlCFDI.CreateElement("cfdi", "Parte", "http://www.sat.gob.mx/cfd/4")
                    Case AccionesNodo.Cerrar
                        ndConcepto.AppendChild(ndParte)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function InformacionAduanera_Parte(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndInformacionAduanera_Parte = xmlCFDI.CreateElement("cfdi", "InformacionAduanera", "http://www.sat.gob.mx/cfd/4")
                    Case AccionesNodo.Cerrar
                        ndParte.AppendChild(ndInformacionAduanera_Parte)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Impuestos_Totales(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndImpuestos_Totales = xmlCFDI.CreateElement("cfdi", "Impuestos", "http://www.sat.gob.mx/cfd/4")
                    Case AccionesNodo.Cerrar
                        ndComprobante.AppendChild(ndImpuestos_Totales)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Retenciones_Totales(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndRetenciones_Totales = xmlCFDI.CreateElement("cfdi", "Retenciones", "http://www.sat.gob.mx/cfd/4")
                    Case AccionesNodo.Cerrar
                        ndImpuestos_Totales.AppendChild(ndRetenciones_Totales)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Retencion_Totales(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndRetencion_Totales = xmlCFDI.CreateElement("cfdi", "Retencion", "http://www.sat.gob.mx/cfd/4")
                    Case AccionesNodo.Cerrar
                        ndRetenciones_Totales.AppendChild(ndRetencion_Totales)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Traslados_Totales(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndTraslados_Totales = xmlCFDI.CreateElement("cfdi", "Traslados", "http://www.sat.gob.mx/cfd/4")
                    Case AccionesNodo.Cerrar
                        ndImpuestos_Totales.AppendChild(ndTraslados_Totales)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Traslado_Totales(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndTraslado_Totales = xmlCFDI.CreateElement("cfdi", "Traslado", "http://www.sat.gob.mx/cfd/4")
                    Case AccionesNodo.Cerrar
                        ndTraslados_Totales.AppendChild(ndTraslado_Totales)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Atributo(ByVal sNodo As String, ByVal sNombreAtributo As String, ByVal sValorAtributo As String, Optional ByVal bObligatorio As Boolean = False, Optional ByVal eTipoCampo As TiposCampo = TiposCampo.Texto) As Boolean

            Dim atParametroAtributo As XmlAttribute

            Try
                If Not bObligatorio Then
                    Select Case eTipoCampo
                        Case TiposCampo.Texto
                            If sValorAtributo.Trim = String.Empty Then
                                Return True
                            End If
                        Case TiposCampo.Entero
                            If Integer.Parse(sValorAtributo.Trim) = 0 Then
                                Return True
                            End If
                        Case TiposCampo.Numerico
                            If Double.Parse(sValorAtributo.Trim) = 0 Then
                                Return True
                            End If
                    End Select
                End If

                atParametroAtributo = xmlCFDI.CreateAttribute(sNombreAtributo.Trim)
                atParametroAtributo.Value = sValorAtributo.Trim

                Select Case sNodo
                    Case "Comprobante"
                        ndComprobante.Attributes.Append(atParametroAtributo)
                    Case "InformacionGlobal"
                        ndInformacionGlobal.Attributes.Append(atParametroAtributo)
                    Case "CFDIRelacionados"
                        ndCFDIRelacionados.Attributes.Append(atParametroAtributo)
                    Case "CfdiRelacionado"
                        ndCfdiRelacionado.Attributes.Append(atParametroAtributo)
                    Case "Emisor"
                        ndEmisor.Attributes.Append(atParametroAtributo)
                    Case "Receptor"
                        ndReceptor.Attributes.Append(atParametroAtributo)
                    Case "Conceptos"
                        ndConceptos.Attributes.Append(atParametroAtributo)
                    Case "Concepto"
                        ndConcepto.Attributes.Append(atParametroAtributo)
                    Case "Impuestos"
                        ndImpuestos.Attributes.Append(atParametroAtributo)
                    Case "Traslados"
                        ndTraslados.Attributes.Append(atParametroAtributo)
                    Case "Traslado"
                        ndTraslado.Attributes.Append(atParametroAtributo)
                    Case "Retenciones"
                        ndRetenciones.Attributes.Append(atParametroAtributo)
                    Case "Retencion"
                        ndRetencion.Attributes.Append(atParametroAtributo)
                    Case "AcuentaTerceros"
                        ndAcuentaTerceros.Attributes.Append(atParametroAtributo)
                    Case "InformacionAduanera"
                        ndInformacionAduanera.Attributes.Append(atParametroAtributo)
                    Case "CuentaPredial"
                        ndCuentaPredial.Attributes.Append(atParametroAtributo)
                    Case "ComplementoConcepto"
                        ndComplementoConcepto.Attributes.Append(atParametroAtributo)
                    Case "Parte"
                        ndParte.Attributes.Append(atParametroAtributo)
                    Case "InformacionAduanera_Parte"
                        ndInformacionAduanera_Parte.Attributes.Append(atParametroAtributo)
                    Case "Impuestos_Totales"
                        ndImpuestos_Totales.Attributes.Append(atParametroAtributo)
                    Case "Retenciones_Totales"
                        ndRetenciones_Totales.Attributes.Append(atParametroAtributo)
                    Case "Retencion_Totales"
                        ndRetencion_Totales.Attributes.Append(atParametroAtributo)
                    Case "Traslados_Totales"
                        ndTraslados_Totales.Attributes.Append(atParametroAtributo)
                    Case "Traslado_Totales"
                        ndTraslado_Totales.Attributes.Append(atParametroAtributo)
                    Case Else
                        Throw New Exception(String.Format("Nodo {0} no encontrado", sNodo))
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Throw New Exception(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message))
            End Try
        End Function

        Protected Friend Function Complemento(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndComplemento = xmlCFDI.CreateElement("cfdi", "Complemento", "http://www.sat.gob.mx/cfd/4")
                    Case AccionesNodo.Cerrar
                        ndComprobante.AppendChild(ndComplemento)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        '----------------------Complemento de pagos-----------------------------------------

        Protected Friend Function ComplementoPagos() As Boolean
            Try
                xmlComplementoPagos = New XmlDocument

                xmlComplementoPagos.LoadXml(Funciones.Genericas.LeerEmbebido("BaseComplementoPago20.xml"))

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Pagos(ByVal eAccion As AccionesNodo) As Boolean

            Dim ndAux As XmlNode

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndPagos = xmlComplementoPagos.DocumentElement
                    Case AccionesNodo.Cerrar
                        ndAux = xmlCFDI.ImportNode(xmlComplementoPagos.DocumentElement, True)

                        ndComplemento.AppendChild(ndAux)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Totales(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndTotales = xmlComplementoPagos.CreateElement("pago20", "Totales", "http://www.sat.gob.mx/Pagos20")
                    Case AccionesNodo.Cerrar
                        ndPagos.AppendChild(ndTotales)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Pago(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndPago = xmlComplementoPagos.CreateElement("pago20", "Pago", "http://www.sat.gob.mx/Pagos20")
                    Case AccionesNodo.Cerrar
                        ndPagos.AppendChild(ndPago)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function DoctoRelacionado(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        Funciones.Genericas.MostrarMensaje("Aqui DoctoRelacionado 2", Variables.Globales.FormasMensajes.BarraEstado)
                        ndDoctoRelacionado = xmlComplementoPagos.CreateElement("pago20", "DoctoRelacionado", "http://www.sat.gob.mx/Pagos20")
                    Case AccionesNodo.Cerrar
                        Funciones.Genericas.MostrarMensaje("Aqui DoctoRelacionado 3", Variables.Globales.FormasMensajes.BarraEstado)
                        ndPago.AppendChild(ndDoctoRelacionado)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function ImpuestosDR(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        Funciones.Genericas.MostrarMensaje("Aqui ImpuestosDR 2", Variables.Globales.FormasMensajes.BarraEstado)
                        ndImpuestosDR = xmlComplementoPagos.CreateElement("pago20", "ImpuestosDR", "http://www.sat.gob.mx/Pagos20")
                    Case AccionesNodo.Cerrar
                        Funciones.Genericas.MostrarMensaje("Aqui ImpuestosDR 3", Variables.Globales.FormasMensajes.BarraEstado)
                        ndDoctoRelacionado.AppendChild(ndImpuestosDR)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function RetencionesDR(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndRetencionesDR = xmlComplementoPagos.CreateElement("pago20", "RetencionesDR", "http://www.sat.gob.mx/Pagos20")
                    Case AccionesNodo.Cerrar
                        ndImpuestosDR.AppendChild(ndRetencionesDR)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function RetencionDR(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndRetencionDR = xmlComplementoPagos.CreateElement("pago20", "RetencionDR", "http://www.sat.gob.mx/Pagos20")
                    Case AccionesNodo.Cerrar
                        ndRetencionesDR.AppendChild(ndRetencionDR)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function TrasladosDR(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        Funciones.Genericas.MostrarMensaje("Aqui TrasladosDR 2", Variables.Globales.FormasMensajes.BarraEstado)
                        ndTrasladosDR = xmlComplementoPagos.CreateElement("pago20", "TrasladosDR", "http://www.sat.gob.mx/Pagos20")
                    Case AccionesNodo.Cerrar
                        Funciones.Genericas.MostrarMensaje("Aqui TrasladosDR 2", Variables.Globales.FormasMensajes.BarraEstado)
                        ndImpuestosDR.AppendChild(ndTrasladosDR)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function TrasladoDR(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndTrasladoDR = xmlComplementoPagos.CreateElement("pago20", "TrasladoDR", "http://www.sat.gob.mx/Pagos20")
                    Case AccionesNodo.Cerrar
                        ndTrasladosDR.AppendChild(ndTrasladoDR)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function ImpuestosP(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndImpuestosP = xmlComplementoPagos.CreateElement("pago20", "ImpuestosP", "http://www.sat.gob.mx/Pagos20")
                    Case AccionesNodo.Cerrar
                        ndPago.AppendChild(ndImpuestosP)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function RetencionesP(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndRetencionesP = xmlComplementoPagos.CreateElement("pago20", "RetencionesP", "http://www.sat.gob.mx/Pagos20")
                    Case AccionesNodo.Cerrar
                        ndImpuestosP.AppendChild(ndRetencionesP)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function RetencionP(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndRetencionP = xmlComplementoPagos.CreateElement("pago20", "RetencionP", "http://www.sat.gob.mx/Pagos20")
                    Case AccionesNodo.Cerrar
                        ndRetencionesP.AppendChild(ndRetencionP)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function TrasladosP(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndTrasladosP = xmlComplementoPagos.CreateElement("pago20", "TrasladosP", "http://www.sat.gob.mx/Pagos20")
                    Case AccionesNodo.Cerrar
                        ndImpuestosP.AppendChild(ndTrasladosP)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function TrasladoP(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndTrasladoP = xmlComplementoPagos.CreateElement("pago20", "TrasladoP", "http://www.sat.gob.mx/Pagos20")
                    Case AccionesNodo.Cerrar
                        ndTrasladosP.AppendChild(ndTrasladoP)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function AtributoPago(ByVal sNodo As String, ByVal sNombreAtributo As String, ByVal sValorAtributo As String, Optional ByVal bObligatorio As Boolean = False, Optional ByVal eTipoCampo As TiposCampo = TiposCampo.Texto) As Boolean

            Dim atParametroAtributo As XmlAttribute

            Try
                If Not bObligatorio Then
                    Select Case eTipoCampo
                        Case TiposCampo.Texto
                            If sValorAtributo.Trim = String.Empty Then
                                Return True
                            End If
                        Case TiposCampo.Entero
                            If Integer.Parse(sValorAtributo.Trim) = 0 Then
                                Return True
                            End If
                        Case TiposCampo.Numerico
                            If Double.Parse(sValorAtributo.Trim) = 0 Then
                                Return True
                            End If
                    End Select
                End If

                atParametroAtributo = xmlComplementoPagos.CreateAttribute(sNombreAtributo.Trim)
                atParametroAtributo.Value = sValorAtributo.Trim

                Select Case sNodo
                    Case "Pagos"
                        ndPagos.Attributes.Append(atParametroAtributo)
                    Case "Totales"
                        ndTotales.Attributes.Append(atParametroAtributo)
                    Case "Pago"
                        ndPago.Attributes.Append(atParametroAtributo)
                    Case "DoctoRelacionado"
                        ndDoctoRelacionado.Attributes.Append(atParametroAtributo)
                    Case "ImpuestosDR"
                        ndImpuestosDR.Attributes.Append(atParametroAtributo)
                    Case "RetencionesDR"
                        ndRetencionesDR.Attributes.Append(atParametroAtributo)
                    Case "RetencionDR"
                        ndRetencionDR.Attributes.Append(atParametroAtributo)
                    Case "TrasladosDR"
                        ndTrasladosDR.Attributes.Append(atParametroAtributo)
                    Case "TrasladoDR"
                        ndTrasladoDR.Attributes.Append(atParametroAtributo)
                    Case "ImpuestosP"
                        ndImpuestosP.Attributes.Append(atParametroAtributo)
                    Case "RetencionesP"
                        ndRetencionesP.Attributes.Append(atParametroAtributo)
                    Case "RetencionP"
                        ndRetencionP.Attributes.Append(atParametroAtributo)
                    Case "TrasladosP"
                        ndTrasladosP.Attributes.Append(atParametroAtributo)
                    Case "TrasladoP"
                        ndTrasladoP.Attributes.Append(atParametroAtributo)
                    Case Else
                        Throw New Exception(String.Format("Nodo {0} no encontrado", sNodo))
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Throw New Exception(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message))
            End Try
        End Function



        Protected Friend Function ComplementoDetallista() As Boolean
            Try
                xmlComplementoDetallista = New XmlDocument

                xmlComplementoDetallista.LoadXml(Funciones.Genericas.LeerEmbebido("BaseDetallista.xml"))

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function




        Protected Friend Function Detallista(ByVal eAccion As AccionesNodo) As Boolean

            Dim ndAux As XmlNode

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndDetallistas = xmlComplementoDetallista.DocumentElement
                    Case AccionesNodo.Cerrar
                        ndAux = xmlCFDI.ImportNode(xmlComplementoDetallista.DocumentElement, True)

                        ndComplemento.AppendChild(ndAux)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_requestForPaymentIdentification(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndrequestForPaymentIdentification = xmlComplementoDetallista.CreateElement("detallista", "requestForPaymentIdentification", "http://www.sat.gob.mx/detallista")
                    Case AccionesNodo.Cerrar
                        ndDetallistas.AppendChild(ndrequestForPaymentIdentification)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Dim Level2 As XmlElement = Nothing

        Protected Friend Function Detallista_entityType(ByVal eAccion As AccionesNodo, ByVal Valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndentityType = xmlComplementoDetallista.CreateElement("detallista", "entityType", "http://www.sat.gob.mx/detallista")
                        ndentityType.InnerText = Valor
                    Case AccionesNodo.Cerrar
                        ndrequestForPaymentIdentification.AppendChild(ndentityType)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_specialInstruction(ByVal eAccion As AccionesNodo, ByVal Valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        Dim attr As XmlAttribute = Nothing
                        ndspecialInstruction = xmlComplementoDetallista.CreateElement("detallista", "specialInstruction", "http://www.sat.gob.mx/detallista")
                        attr = xmlComplementoDetallista.CreateAttribute("code")
                        attr.Value = Valor.Trim

                        ndspecialInstruction.Attributes.Append(attr)

                    Case AccionesNodo.Cerrar
                        ndDetallistas.AppendChild(ndspecialInstruction)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_text(ByVal eAccion As AccionesNodo, ByVal Valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndText = xmlComplementoDetallista.CreateElement("detallista", "text", "http://www.sat.gob.mx/detallista")
                        ndText.InnerText = Valor
                    Case AccionesNodo.Cerrar
                        ndspecialInstruction.AppendChild(ndText)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_orderIdentification(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndorderIdentification = xmlComplementoDetallista.CreateElement("detallista", "orderIdentification", "http://www.sat.gob.mx/detallista")
                    Case AccionesNodo.Cerrar
                        ndDetallistas.AppendChild(ndorderIdentification)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_referenceIdentification(ByVal eAccion As AccionesNodo, ByVal Valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir

                        Dim attr As XmlAttribute = Nothing

                        ndreferenceIdentification = xmlComplementoDetallista.CreateElement("detallista", "referenceIdentification", "http://www.sat.gob.mx/detallista")
                        ndreferenceIdentification.InnerText = Valor

                        attr = xmlComplementoDetallista.CreateAttribute("type")
                        attr.Value = "ON"

                        ndreferenceIdentification.Attributes.Append(attr)

                    Case AccionesNodo.Cerrar
                        ndorderIdentification.AppendChild(ndreferenceIdentification)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function



        Protected Friend Function Detallista_ReferenceDate(ByVal eAccion As AccionesNodo, ByVal Valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndReferenceDate = xmlComplementoDetallista.CreateElement("detallista", "ReferenceDate", "http://www.sat.gob.mx/detallista")
                        ndReferenceDate.InnerText = Valor
                    Case AccionesNodo.Cerrar
                        ndorderIdentification.AppendChild(ndReferenceDate)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        'AdditionalInformation

        Protected Friend Function Detallista_AdditionalInformation(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndAdditionalInformation = xmlComplementoDetallista.CreateElement("detallista", "AdditionalInformation", "http://www.sat.gob.mx/detallista")
                    Case AccionesNodo.Cerrar
                        ndDetallistas.AppendChild(ndAdditionalInformation)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        'referenceIdentification

        Protected Friend Function Detallista_referenceIdentification2(ByVal eAccion As AccionesNodo, ByVal Valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir

                        Dim attr As XmlAttribute = Nothing

                        ndreferenceIdentification2 = xmlComplementoDetallista.CreateElement("detallista", "referenceIdentification", "http://www.sat.gob.mx/detallista")
                        ndreferenceIdentification2.InnerText = Valor

                        attr = xmlComplementoDetallista.CreateAttribute("type")
                        attr.Value = "DQ"

                        ndreferenceIdentification2.Attributes.Append(attr)


                    Case AccionesNodo.Cerrar
                        ndAdditionalInformation.AppendChild(ndreferenceIdentification2)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_DeliveryNote(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndDeliveryNote = xmlComplementoDetallista.CreateElement("detallista", "DeliveryNote", "http://www.sat.gob.mx/detallista")
                    Case AccionesNodo.Cerrar
                        ndDetallistas.AppendChild(ndDeliveryNote)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_referenceIdentification3(ByVal eAccion As AccionesNodo, ByVal Valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndreferenceIdentification3 = xmlComplementoDetallista.CreateElement("detallista", "referenceIdentification", "http://www.sat.gob.mx/detallista")
                        ndreferenceIdentification3.InnerText = Valor
                    Case AccionesNodo.Cerrar
                        ndDeliveryNote.AppendChild(ndreferenceIdentification3)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function



        Protected Friend Function Detallista_ReferenceDate3(ByVal eAccion As AccionesNodo, ByVal Valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndReferenceDate3 = xmlComplementoDetallista.CreateElement("detallista", "ReferenceDate", "http://www.sat.gob.mx/detallista")
                        ndReferenceDate3.InnerText = Valor
                    Case AccionesNodo.Cerrar
                        ndDeliveryNote.AppendChild(ndReferenceDate3)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_buyer(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndbuyer = xmlComplementoDetallista.CreateElement("detallista", "buyer", "http://www.sat.gob.mx/detallista")
                    Case AccionesNodo.Cerrar
                        ndDetallistas.AppendChild(ndbuyer)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_gln(ByVal eAccion As AccionesNodo, ByVal Valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndgln = xmlComplementoDetallista.CreateElement("detallista", "gln", "http://www.sat.gob.mx/detallista")
                        ndgln.InnerText = Valor
                    Case AccionesNodo.Cerrar
                        ndbuyer.AppendChild(ndgln)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_seller(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndseller = xmlComplementoDetallista.CreateElement("detallista", "seller", "http://www.sat.gob.mx/detallista")
                    Case AccionesNodo.Cerrar
                        ndDetallistas.AppendChild(ndseller)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_gln2(ByVal eAccion As AccionesNodo, ByVal Valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndgln2 = xmlComplementoDetallista.CreateElement("detallista", "gln", "http://www.sat.gob.mx/detallista")
                        ndgln2.InnerText = Valor
                    Case AccionesNodo.Cerrar
                        ndseller.AppendChild(ndgln2)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_alternatePartyIdentification2(ByVal eAccion As AccionesNodo, ByVal Valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir

                        Dim attr As XmlAttribute = Nothing

                        ndalternatePartyIdentification2 = xmlComplementoDetallista.CreateElement("detallista", "alternatePartyIdentification", "http://www.sat.gob.mx/detallista")
                        ndalternatePartyIdentification2.InnerText = Valor

                        attr = xmlComplementoDetallista.CreateAttribute("type")
                        attr.Value = "SELLER_ASSIGNED_IDENTIFIER_FOR_A_PARTY"

                        ndalternatePartyIdentification2.Attributes.Append(attr)



                    Case AccionesNodo.Cerrar
                        ndseller.AppendChild(ndalternatePartyIdentification2)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_allowanceCharge(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        Dim attr1 As XmlAttribute = Nothing
                        Dim attr2 As XmlAttribute = Nothing

                        ndallowanceCharge = xmlComplementoDetallista.CreateElement("detallista", "allowanceCharge", "http://www.sat.gob.mx/detallista")

                        attr1 = xmlComplementoDetallista.CreateAttribute("settlementType")
                        attr1.Value = "BILL_BACK"

                        ndallowanceCharge.Attributes.Append(attr1)

                        attr2 = xmlComplementoDetallista.CreateAttribute("allowanceChargeType")
                        attr2.Value = "ALLOWANCE_GLOBAL"

                        ndallowanceCharge.Attributes.Append(attr2)
                    Case AccionesNodo.Cerrar
                        ndDetallistas.AppendChild(ndallowanceCharge)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_specialServicesType(ByVal eAccion As AccionesNodo, ByVal Valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndspecialServicesType = xmlComplementoDetallista.CreateElement("detallista", "specialServicesType", "http://www.sat.gob.mx/detallista")
                        ndspecialServicesType.InnerText = Valor
                    Case AccionesNodo.Cerrar
                        ndallowanceCharge.AppendChild(ndspecialServicesType)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_monetaryAmountOrPercentage(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir

                        ndmonetaryAmountOrPercentage = xmlComplementoDetallista.CreateElement("detallista", "monetaryAmountOrPercentage", "http://www.sat.gob.mx/detallista")

                    Case AccionesNodo.Cerrar
                        ndallowanceCharge.AppendChild(ndmonetaryAmountOrPercentage)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_rate(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir

                        ndrate = xmlComplementoDetallista.CreateElement("detallista", "rate", "http://www.sat.gob.mx/detallista")

                        Dim attr1 As XmlAttribute = Nothing

                        attr1 = xmlComplementoDetallista.CreateAttribute("base")
                        attr1.Value = "INVOICE_VALUE"

                        ndrate.Attributes.Append(attr1)

                    Case AccionesNodo.Cerrar
                        ndmonetaryAmountOrPercentage.AppendChild(ndrate)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_percentage(ByVal eAccion As AccionesNodo, ByVal Valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndpercentage = xmlComplementoDetallista.CreateElement("detallista", "percentage", "http://www.sat.gob.mx/detallista")
                        ndpercentage.InnerText = Valor
                    Case AccionesNodo.Cerrar
                        ndrate.AppendChild(ndpercentage)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_lineItem(ByVal eAccion As AccionesNodo, ByVal vType As String, ByVal vNumber As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir

                        ndlineItem = xmlComplementoDetallista.CreateElement("detallista", "lineItem", "http://www.sat.gob.mx/detallista")

                        Dim attr1 As XmlAttribute = Nothing
                        Dim attr2 As XmlAttribute = Nothing

                        attr1 = xmlComplementoDetallista.CreateAttribute("type")
                        attr1.Value = vType

                        ndlineItem.Attributes.Append(attr1)

                        attr2 = xmlComplementoDetallista.CreateAttribute("number")
                        attr2.Value = vNumber

                        ndlineItem.Attributes.Append(attr2)

                    Case AccionesNodo.Cerrar
                        ndDetallistas.AppendChild(ndlineItem)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_tradeItemIdentification(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir

                        ndtradeItemIdentification = xmlComplementoDetallista.CreateElement("detallista", "tradeItemIdentification", "http://www.sat.gob.mx/detallista")

                    Case AccionesNodo.Cerrar
                        ndlineItem.AppendChild(ndtradeItemIdentification)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_gtin(ByVal eAccion As AccionesNodo, ByVal Valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir

                        ndgtin = xmlComplementoDetallista.CreateElement("detallista", "gtin", "http://www.sat.gob.mx/detallista")
                        ndgtin.InnerText = Valor
                    Case AccionesNodo.Cerrar
                        ndtradeItemIdentification.AppendChild(ndgtin)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function


        Protected Friend Function Detallista_alternateTradeItemIdentification(ByVal eAccion As AccionesNodo, ByVal Valor As String, ByVal vType As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir

                        ndalternateTradeItemIdentification = xmlComplementoDetallista.CreateElement("detallista", "alternateTradeItemIdentification", "http://www.sat.gob.mx/detallista")
                        ndalternateTradeItemIdentification.InnerText = Valor

                        Dim attr1 As XmlAttribute = Nothing

                        attr1 = xmlComplementoDetallista.CreateAttribute("type")
                        attr1.Value = vType

                        ndalternateTradeItemIdentification.Attributes.Append(attr1)

                    Case AccionesNodo.Cerrar
                        ndlineItem.AppendChild(ndalternateTradeItemIdentification)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_tradeItemDescriptionInformation(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir

                        ndtradeItemDescriptionInformation = xmlComplementoDetallista.CreateElement("detallista", "tradeItemDescriptionInformation", "http://www.sat.gob.mx/detallista")

                        'Dim attr1 As XmlAttribute = Nothing

                        'attr1 = xmlComplementoDetallista.CreateAttribute("language")
                        'attr1.Value = "ES"

                        'ndalternateTradeItemIdentification.Attributes.Append(attr1)

                    Case AccionesNodo.Cerrar
                        ndlineItem.AppendChild(ndtradeItemDescriptionInformation)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_longText(ByVal eAccion As AccionesNodo, ByVal Valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir

                        ndlongText = xmlComplementoDetallista.CreateElement("detallista", "longText", "http://www.sat.gob.mx/detallista")
                        ndlongText.InnerText = Valor

                    Case AccionesNodo.Cerrar
                        ndtradeItemDescriptionInformation.AppendChild(ndlongText)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_invoicedQuantity(ByVal eAccion As AccionesNodo, ByVal Valor As String, ByVal vunitOfMeasure As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir

                        ndinvoicedQuantity = xmlComplementoDetallista.CreateElement("detallista", "invoicedQuantity", "http://www.sat.gob.mx/detallista")
                        ndinvoicedQuantity.InnerText = Valor

                        Dim attr1 As XmlAttribute = Nothing

                        attr1 = xmlComplementoDetallista.CreateAttribute("unitOfMeasure")
                        attr1.Value = vunitOfMeasure

                        ndinvoicedQuantity.Attributes.Append(attr1)

                    Case AccionesNodo.Cerrar
                        ndlineItem.AppendChild(ndinvoicedQuantity)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_grossPrice(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir

                        ndgrossPrice = xmlComplementoDetallista.CreateElement("detallista", "grossPrice", "http://www.sat.gob.mx/detallista")

                    Case AccionesNodo.Cerrar
                        ndlineItem.AppendChild(ndgrossPrice)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_Amount(ByVal eAccion As AccionesNodo, ByVal Valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir

                        ndAmount = xmlComplementoDetallista.CreateElement("detallista", "Amount", "http://www.sat.gob.mx/detallista")
                        ndAmount.InnerText = Valor

                    Case AccionesNodo.Cerrar
                        ndgrossPrice.AppendChild(ndAmount)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_netPrice(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir

                        ndnetPrice = xmlComplementoDetallista.CreateElement("detallista", "netPrice", "http://www.sat.gob.mx/detallista")

                    Case AccionesNodo.Cerrar
                        ndlineItem.AppendChild(ndnetPrice)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_Amount2(ByVal eAccion As AccionesNodo, ByVal Valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir

                        ndAmount2 = xmlComplementoDetallista.CreateElement("detallista", "Amount", "http://www.sat.gob.mx/detallista")
                        ndAmount2.InnerText = Valor

                    Case AccionesNodo.Cerrar
                        ndnetPrice.AppendChild(ndAmount2)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_totalLineAmount(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir

                        ndtotalLineAmount = xmlComplementoDetallista.CreateElement("detallista", "totalLineAmount", "http://www.sat.gob.mx/detallista")

                    Case AccionesNodo.Cerrar
                        ndlineItem.AppendChild(ndtotalLineAmount)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_grossAmount(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir

                        ndgrossAmount = xmlComplementoDetallista.CreateElement("detallista", "grossAmount", "http://www.sat.gob.mx/detallista")

                    Case AccionesNodo.Cerrar
                        ndtotalLineAmount.AppendChild(ndgrossAmount)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_Amount3(ByVal eAccion As AccionesNodo, ByVal Valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir

                        ndAmount3 = xmlComplementoDetallista.CreateElement("detallista", "Amount", "http://www.sat.gob.mx/detallista")
                        ndAmount3.InnerText = Valor

                    Case AccionesNodo.Cerrar
                        ndgrossAmount.AppendChild(ndAmount3)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_netAmount(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir

                        ndnetAmount = xmlComplementoDetallista.CreateElement("detallista", "netAmount", "http://www.sat.gob.mx/detallista")

                    Case AccionesNodo.Cerrar
                        ndtotalLineAmount.AppendChild(ndnetAmount)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_Amount4(ByVal eAccion As AccionesNodo, ByVal Valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir

                        ndAmount4 = xmlComplementoDetallista.CreateElement("detallista", "Amount", "http://www.sat.gob.mx/detallista")
                        ndAmount4.InnerText = Valor

                    Case AccionesNodo.Cerrar
                        ndnetAmount.AppendChild(ndAmount4)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_totalAmount(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir

                        ndtotalAmount = xmlComplementoDetallista.CreateElement("detallista", "totalAmount", "http://www.sat.gob.mx/detallista")

                    Case AccionesNodo.Cerrar
                        ndDetallistas.AppendChild(ndtotalAmount)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_Amount5(ByVal eAccion As AccionesNodo, ByVal Valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir

                        ndAmount5 = xmlComplementoDetallista.CreateElement("detallista", "Amount", "http://www.sat.gob.mx/detallista")
                        ndAmount5.InnerText = Valor

                    Case AccionesNodo.Cerrar
                        ndtotalAmount.AppendChild(ndAmount5)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_TotalAllowanceCharge(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir

                        ndTotalAllowanceCharge = xmlComplementoDetallista.CreateElement("detallista", "TotalAllowanceCharge", "http://www.sat.gob.mx/detallista")

                        Dim attr1 As XmlAttribute = Nothing

                        attr1 = xmlComplementoDetallista.CreateAttribute("allowanceOrChargeType")
                        attr1.Value = "ALLOWANCE"

                        ndTotalAllowanceCharge.Attributes.Append(attr1)

                    Case AccionesNodo.Cerrar
                        ndDetallistas.AppendChild(ndTotalAllowanceCharge)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_specialServicesType2(ByVal eAccion As AccionesNodo, ByVal Valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir

                        ndspecialServicesType2 = xmlComplementoDetallista.CreateElement("detallista", "specialServicesType", "http://www.sat.gob.mx/detallista")
                        ndspecialServicesType2.InnerText = Valor

                    Case AccionesNodo.Cerrar
                        ndTotalAllowanceCharge.AppendChild(ndspecialServicesType2)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Detallista_Amount6(ByVal eAccion As AccionesNodo, ByVal Valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir

                        ndAmount6 = xmlComplementoDetallista.CreateElement("detallista", "Amount", "http://www.sat.gob.mx/detallista")
                        ndAmount6.InnerText = Valor

                    Case AccionesNodo.Cerrar
                        ndTotalAllowanceCharge.AppendChild(ndAmount6)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndComplemento = xmlCFDI.CreateElement("cfdi", "Addenda", "http://www.sat.gob.mx/cfd/4")
                    Case AccionesNodo.Cerrar
                        ndComprobante.AppendChild(ndComplemento)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_requestForPayment(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndrequestForPayment = xmlCFDI.CreateElement("requestForPayment")

                        Dim attr1 As XmlAttribute = Nothing

                        attr1 = xmlCFDI.CreateAttribute("DeliveryDate")
                        attr1.Value = "2023-03-17"

                        ndrequestForPayment.Attributes.Append(attr1)

                        attr1 = Nothing

                        attr1 = xmlCFDI.CreateAttribute("documentStatus")
                        attr1.Value = "ORIGINAL"

                        ndrequestForPayment.Attributes.Append(attr1)

                        attr1 = Nothing

                        attr1 = xmlCFDI.CreateAttribute("documentStructureVersion")
                        attr1.Value = "AMC7.1"

                        ndrequestForPayment.Attributes.Append(attr1)

                        attr1 = Nothing

                        attr1 = xmlCFDI.CreateAttribute("contentVersion")
                        attr1.Value = "1.3.1"

                        ndrequestForPayment.Attributes.Append(attr1)

                        attr1 = Nothing

                        attr1 = xmlCFDI.CreateAttribute("type")
                        attr1.Value = "SimpleInvoiceType"

                        ndrequestForPayment.Attributes.Append(attr1)

                    Case AccionesNodo.Cerrar
                        ndComplemento.AppendChild(ndrequestForPayment)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_requestForPaymentIdentification(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndrequestForPaymentIdentification = xmlCFDI.CreateElement("requestForPaymentIdentification")
                    Case AccionesNodo.Cerrar
                        ndrequestForPayment.AppendChild(ndrequestForPaymentIdentification)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_entityType(ByVal eAccion As AccionesNodo, ByVal Valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndentityType = xmlCFDI.CreateElement("entityType")
                        ndentityType.InnerText = Valor
                    Case AccionesNodo.Cerrar
                        ndrequestForPaymentIdentification.AppendChild(ndentityType)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_uniqueCreatorIdentification(ByVal eAccion As AccionesNodo, ByVal Valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        nduniqueCreatorIdentification = xmlCFDI.CreateElement("uniqueCreatorIdentification")
                        nduniqueCreatorIdentification.InnerText = Valor
                    Case AccionesNodo.Cerrar
                        ndrequestForPayment.AppendChild(nduniqueCreatorIdentification)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_specialInstruction(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndspecialInstruction = xmlCFDI.CreateElement("specialInstruction")

                        Dim attr1 As XmlAttribute = Nothing

                        attr1 = xmlCFDI.CreateAttribute("code")
                        attr1.Value = "AAB"

                        ndspecialInstruction.Attributes.Append(attr1)

                    Case AccionesNodo.Cerrar
                        ndrequestForPayment.AppendChild(ndspecialInstruction)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function


        Protected Friend Function Addenda_Kymberly_text(ByVal eAccion As AccionesNodo, ByVal Valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndText = xmlCFDI.CreateElement("text")
                        ndText.InnerText = Valor
                    Case AccionesNodo.Cerrar
                        ndspecialInstruction.AppendChild(ndText)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_AdditionalInformation(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndAdditionalInformation = xmlCFDI.CreateElement("AdditionalInformation")
                    Case AccionesNodo.Cerrar
                        ndrequestForPayment.AppendChild(ndAdditionalInformation)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function


        Protected Friend Function Addenda_Kymberly_referenceIdentification(ByVal eAccion As AccionesNodo, ByVal Valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndreferenceIdentification = xmlCFDI.CreateElement("referenceIdentification")
                        ndreferenceIdentification.InnerText = Valor

                        Dim attr1 As XmlAttribute = Nothing

                        attr1 = xmlCFDI.CreateAttribute("type")
                        attr1.Value = "ON"

                        ndreferenceIdentification.Attributes.Append(attr1)

                    Case AccionesNodo.Cerrar
                        ndAdditionalInformation.AppendChild(ndreferenceIdentification)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_seller(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndseller = xmlCFDI.CreateElement("seller")
                    Case AccionesNodo.Cerrar
                        ndrequestForPayment.AppendChild(ndseller)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_alternatePartyIdentification(ByVal eAccion As AccionesNodo, ByVal Valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndalternatePartyIdentification = xmlCFDI.CreateElement("alternatePartyIdentification")
                        ndalternatePartyIdentification.InnerText = Valor

                        Dim attr1 As XmlAttribute = Nothing

                        attr1 = xmlCFDI.CreateAttribute("type")
                        attr1.Value = "SELLER_ASSIGNED_IDENTIFIER_FOR_A_PARTY"

                        ndalternatePartyIdentification.Attributes.Append(attr1)

                    Case AccionesNodo.Cerrar
                        ndseller.AppendChild(ndalternatePartyIdentification)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_paymentTerms(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndpaymentTerms = xmlCFDI.CreateElement("paymentTerms")
                    Case AccionesNodo.Cerrar
                        ndrequestForPayment.AppendChild(ndpaymentTerms)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_netPayment(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndnetPayment = xmlCFDI.CreateElement("netPayment")

                        Dim attr1 As XmlAttribute = Nothing

                        attr1 = xmlCFDI.CreateAttribute("netPaymentTermsType")
                        attr1.Value = "BASIC_NET"

                        ndnetPayment.Attributes.Append(attr1)

                    Case AccionesNodo.Cerrar
                        ndpaymentTerms.AppendChild(ndnetPayment)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_paymentTimePeriod(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndpaymentTimePeriod = xmlCFDI.CreateElement("paymentTimePeriod")
                    Case AccionesNodo.Cerrar
                        ndnetPayment.AppendChild(ndpaymentTimePeriod)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_timePeriodDue(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndtimePeriodDue = xmlCFDI.CreateElement("timePeriodDue")

                        Dim attr1 As XmlAttribute = Nothing

                        attr1 = xmlCFDI.CreateAttribute("timePeriod")
                        attr1.Value = "DAYS"

                        ndtimePeriodDue.Attributes.Append(attr1)

                    Case AccionesNodo.Cerrar
                        ndpaymentTimePeriod.AppendChild(ndtimePeriodDue)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_timePeriodDue_value(ByVal eAccion As AccionesNodo, ByVal Valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndvalue = xmlCFDI.CreateElement("value")
                        ndvalue.InnerText = Valor
                    Case AccionesNodo.Cerrar
                        ndtimePeriodDue.AppendChild(ndvalue)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_shipmentDetail(ByVal eAccion As AccionesNodo, ByVal valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndshipmentDetail = xmlCFDI.CreateElement("shipmentDetail")
                        ndshipmentDetail.InnerText = valor
                    Case AccionesNodo.Cerrar
                        ndrequestForPayment.AppendChild(ndshipmentDetail)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_lineItem(ByVal eAccion As AccionesNodo, ByVal vType As String, ByVal vNumber As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndlineItem = xmlCFDI.CreateElement("lineItem")

                        Dim attr1 As XmlAttribute = Nothing
                        Dim attr2 As XmlAttribute = Nothing

                        Funciones.Genericas.MostrarMensaje("Addenda Addenda_Kymberly_lineItem 001", Variables.Globales.FormasMensajes.BarraEstado)

                        attr1 = xmlCFDI.CreateAttribute("type")
                        attr1.Value = vType

                        Funciones.Genericas.MostrarMensaje("Addenda Addenda_Kymberly_lineItem 002", Variables.Globales.FormasMensajes.BarraEstado)

                        ndlineItem.Attributes.Append(attr1)

                        attr2 = xmlCFDI.CreateAttribute("number")
                        attr2.Value = vNumber

                        Funciones.Genericas.MostrarMensaje("Addenda Addenda_Kymberly_lineItem 003", Variables.Globales.FormasMensajes.BarraEstado)

                        ndlineItem.Attributes.Append(attr2)

                        Funciones.Genericas.MostrarMensaje("Addenda Addenda_Kymberly_lineItem 004", Variables.Globales.FormasMensajes.BarraEstado)

                    Case AccionesNodo.Cerrar
                        ndrequestForPayment.AppendChild(ndlineItem)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_lineItem_tradeItemIdentification(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndtradeItemIdentification = xmlCFDI.CreateElement("tradeItemIdentification")

                    Case AccionesNodo.Cerrar
                        ndlineItem.AppendChild(ndtradeItemIdentification)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_lineItem_tradeItemIdentification_gtin(ByVal eAccion As AccionesNodo, ByVal valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndgtin = xmlCFDI.CreateElement("gtin")
                        ndgtin.InnerText = valor
                    Case AccionesNodo.Cerrar
                        ndtradeItemIdentification.AppendChild(ndgtin)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_lineItem_alternateTradeItemIdentification(ByVal eAccion As AccionesNodo, ByVal vType As String, ByVal valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndalternateTradeItemIdentification = xmlCFDI.CreateElement("alternateTradeItemIdentification")
                        ndalternateTradeItemIdentification.InnerText = valor

                        Dim attr1 As XmlAttribute = Nothing

                        attr1 = xmlCFDI.CreateAttribute("type")
                        attr1.Value = vType

                        ndalternateTradeItemIdentification.Attributes.Append(attr1)

                    Case AccionesNodo.Cerrar
                        ndlineItem.AppendChild(ndalternateTradeItemIdentification)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_tradeItemDescriptionInformation(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndtradeItemDescriptionInformation = xmlCFDI.CreateElement("tradeItemDescriptionInformation")

                    Case AccionesNodo.Cerrar
                        ndlineItem.AppendChild(ndtradeItemDescriptionInformation)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_longText(ByVal eAccion As AccionesNodo, ByVal valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndlongText = xmlCFDI.CreateElement("longText")
                        ndlongText.InnerText = valor

                    Case AccionesNodo.Cerrar
                        ndtradeItemDescriptionInformation.AppendChild(ndlongText)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_lineItem_invoicedQuantity(ByVal eAccion As AccionesNodo, ByVal vunitOfMeasure As String, ByVal valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndinvoicedQuantity = xmlCFDI.CreateElement("invoicedQuantity")
                        ndinvoicedQuantity.InnerText = valor

                        Dim attr1 As XmlAttribute = Nothing

                        attr1 = xmlCFDI.CreateAttribute("unitOfMeasure")
                        attr1.Value = vunitOfMeasure

                        ndinvoicedQuantity.Attributes.Append(attr1)

                    Case AccionesNodo.Cerrar
                        ndlineItem.AppendChild(ndinvoicedQuantity)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_grossPrice(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndgrossPrice = xmlCFDI.CreateElement("grossPrice")

                    Case AccionesNodo.Cerrar
                        ndlineItem.AppendChild(ndgrossPrice)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_Amount(ByVal eAccion As AccionesNodo, ByVal valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndAmount = xmlCFDI.CreateElement("Amount")
                        ndAmount.InnerText = valor

                    Case AccionesNodo.Cerrar
                        ndgrossPrice.AppendChild(ndAmount)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_AdditionalInformation2(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndAdditionalInformation2 = xmlCFDI.CreateElement("AdditionalInformation")

                    Case AccionesNodo.Cerrar
                        ndlineItem.AppendChild(ndAdditionalInformation2)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_referenceIdentification2(ByVal eAccion As AccionesNodo, ByVal valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndreferenceIdentification2 = xmlCFDI.CreateElement("referenceIdentification")

                        Dim attr1 As XmlAttribute = Nothing

                        attr1 = xmlCFDI.CreateAttribute("type")
                        attr1.Value = "ON"

                        ndreferenceIdentification2.Attributes.Append(attr1)
                    Case AccionesNodo.Cerrar
                        ndAdditionalInformation2.AppendChild(ndreferenceIdentification2)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_totalLineAmount(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndtotalLineAmount = xmlCFDI.CreateElement("totalLineAmount")

                    Case AccionesNodo.Cerrar
                        ndlineItem.AppendChild(ndtotalLineAmount)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_grossAmount(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndgrossAmount = xmlCFDI.CreateElement("grossAmount")

                    Case AccionesNodo.Cerrar
                        ndtotalLineAmount.AppendChild(ndgrossAmount)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_Amount2(ByVal eAccion As AccionesNodo, ByVal valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndAmount2 = xmlCFDI.CreateElement("Amount")
                        ndAmount2.InnerText = valor
                    Case AccionesNodo.Cerrar
                        ndgrossAmount.AppendChild(ndAmount2)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_baseAmount(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndbaseAmount = xmlCFDI.CreateElement("baseAmount")

                    Case AccionesNodo.Cerrar
                        ndrequestForPayment.AppendChild(ndbaseAmount)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_Amount5(ByVal eAccion As AccionesNodo, ByVal valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndAmount5 = xmlCFDI.CreateElement("Amount")
                        ndAmount5.InnerText = valor
                    Case AccionesNodo.Cerrar
                        ndbaseAmount.AppendChild(ndAmount5)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_tax(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndtax = xmlCFDI.CreateElement("tax")

                        Dim attr1 As XmlAttribute = Nothing

                        attr1 = xmlCFDI.CreateAttribute("type")
                        attr1.Value = "VAT"

                        ndtax.Attributes.Append(attr1)

                    Case AccionesNodo.Cerrar
                        ndrequestForPayment.AppendChild(ndtax)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_taxPercentage(ByVal eAccion As AccionesNodo, ByVal valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndtaxPercentage = xmlCFDI.CreateElement("taxPercentage")
                        ndtaxPercentage.InnerText = valor
                    Case AccionesNodo.Cerrar
                        ndtax.AppendChild(ndtaxPercentage)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_taxAmount(ByVal eAccion As AccionesNodo, ByVal valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndtaxAmount = xmlCFDI.CreateElement("taxAmount")
                        ndtaxAmount.InnerText = valor
                    Case AccionesNodo.Cerrar
                        ndtax.AppendChild(ndtaxAmount)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_taxCategory(ByVal eAccion As AccionesNodo, ByVal valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndtaxCategory = xmlCFDI.CreateElement("taxCategory")
                        ndtaxCategory.InnerText = valor
                    Case AccionesNodo.Cerrar
                        ndtax.AppendChild(ndtaxCategory)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Kymberly_payableAmount(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndpayableAmount = xmlCFDI.CreateElement("payableAmount")

                    Case AccionesNodo.Cerrar
                        ndrequestForPayment.AppendChild(ndpayableAmount)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        'ndAmount9

        Protected Friend Function Addenda_Kymberly_Amount9(ByVal eAccion As AccionesNodo, ByVal valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndAmount9 = xmlCFDI.CreateElement("Amount")
                        ndAmount9.InnerText = valor
                    Case AccionesNodo.Cerrar
                        ndpayableAmount.AppendChild(ndAmount9)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Sub SetAddenda(ByVal Ruta As String)
            Try
                Funciones.Genericas.MostrarMensaje("Addenda SetAddenda 1", Variables.Globales.FormasMensajes.BarraEstado)

                Dim DocXML As New XmlDocument

                Funciones.Genericas.MostrarMensaje("Addenda SetAddenda 2", Variables.Globales.FormasMensajes.BarraEstado)

                DocXML.Load(Ruta)

                Funciones.Genericas.MostrarMensaje("Addenda SetAddenda 3", Variables.Globales.FormasMensajes.BarraEstado)

                xmlCFDI = DocXML

                Funciones.Genericas.MostrarMensaje("Addenda SetAddenda 4", Variables.Globales.FormasMensajes.BarraEstado)
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
            End Try
        End Sub

        Protected Friend Function Addenda_Nestle_general(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndKgeneral = xmlCFDI.CreateElement("general")

                    Case AccionesNodo.Cerrar
                        ndComplemento.AppendChild(ndKgeneral)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Nestle_FacturaOriginal(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndKFacturaOriginal = xmlCFDI.CreateElement("FacturaOriginal")

                    Case AccionesNodo.Cerrar
                        ndKgeneral.AppendChild(ndKFacturaOriginal)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Nestle_FechaEntrega(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndKFechaEntrega = xmlCFDI.CreateElement("FechaEntrega")

                    Case AccionesNodo.Cerrar
                        ndKgeneral.AppendChild(ndKFechaEntrega)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Nestle_FechaEnvio(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndKFechaEnvio = xmlCFDI.CreateElement("FechaEnvio")

                    Case AccionesNodo.Cerrar
                        ndKgeneral.AppendChild(ndKFechaEnvio)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Nestle_FechaVencimiento(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndKFechaVencimiento = xmlCFDI.CreateElement("FechaVencimiento")

                    Case AccionesNodo.Cerrar
                        ndKgeneral.AppendChild(ndKFechaVencimiento)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Nestle_OrdenCompra(ByVal eAccion As AccionesNodo, ByVal valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndKOrdenCompra = xmlCFDI.CreateElement("OrdenCompra")
                        ndKOrdenCompra.InnerText = valor
                    Case AccionesNodo.Cerrar
                        ndKgeneral.AppendChild(ndKOrdenCompra)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Nestle_NumCliente(ByVal eAccion As AccionesNodo, ByVal valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndKNumClienteOB10 = xmlCFDI.CreateElement("NumClienteOB10")
                        ndKNumClienteOB10.InnerText = valor
                    Case AccionesNodo.Cerrar
                        ndKgeneral.AppendChild(ndKNumClienteOB10)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Nestle_EnviarNombre(ByVal eAccion As AccionesNodo, ByVal valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndKEnviarNombre = xmlCFDI.CreateElement("EnviarNombre")
                        ndKEnviarNombre.InnerText = valor
                    Case AccionesNodo.Cerrar
                        ndKgeneral.AppendChild(ndKEnviarNombre)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Nestle_EnviarDireccion1(ByVal eAccion As AccionesNodo, ByVal valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndKEnviarDireccion1 = xmlCFDI.CreateElement("EnviarDireccion1")
                        ndKEnviarDireccion1.InnerText = valor
                    Case AccionesNodo.Cerrar
                        ndKgeneral.AppendChild(ndKEnviarDireccion1)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Nestle_EnviarDireccion2(ByVal eAccion As AccionesNodo, ByVal valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndKEnviarDireccion2 = xmlCFDI.CreateElement("EnviarDireccion2")
                        ndKEnviarDireccion2.InnerText = valor
                    Case AccionesNodo.Cerrar
                        ndKgeneral.AppendChild(ndKEnviarDireccion2)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Nestle_EnviarCiudad(ByVal eAccion As AccionesNodo, ByVal valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndKEnviarCiudad = xmlCFDI.CreateElement("EnviarCiudad")
                        ndKEnviarCiudad.InnerText = valor
                    Case AccionesNodo.Cerrar
                        ndKgeneral.AppendChild(ndKEnviarCiudad)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Nestle_EnviarEstado(ByVal eAccion As AccionesNodo, ByVal valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndKEnviarEstado = xmlCFDI.CreateElement("EnviarEstado")
                        ndKEnviarEstado.InnerText = valor
                    Case AccionesNodo.Cerrar
                        ndKgeneral.AppendChild(ndKEnviarEstado)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Nestle_EnviarCP(ByVal eAccion As AccionesNodo, ByVal valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndKEnviarCP = xmlCFDI.CreateElement("EnviarCP")
                        ndKEnviarCP.InnerText = valor
                    Case AccionesNodo.Cerrar
                        ndKgeneral.AppendChild(ndKEnviarCP)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Nestle_DetalleLineaFactura(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndKDetalleLineaFactura = xmlCFDI.CreateElement("DetalleLineaFactura")
                    Case AccionesNodo.Cerrar
                        ndComplemento.AppendChild(ndKDetalleLineaFactura)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Nestle_Detalle(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndKDetalle = xmlCFDI.CreateElement("Detalle")
                    Case AccionesNodo.Cerrar
                        ndKDetalleLineaFactura.AppendChild(ndKDetalle)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Nestle_OrdenCompraLinea(ByVal eAccion As AccionesNodo, ByVal valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndKOrdenCompraLinea = xmlCFDI.CreateElement("OrdenCompraLinea")
                        ndKOrdenCompraLinea.InnerText = valor
                    Case AccionesNodo.Cerrar
                        ndKDetalle.AppendChild(ndKOrdenCompraLinea)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Nestle_OrdenCompra2(ByVal eAccion As AccionesNodo, ByVal valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndKOrdenCompra2 = xmlCFDI.CreateElement("OrdenCompra")
                        ndKOrdenCompra2.InnerText = valor
                    Case AccionesNodo.Cerrar
                        ndKDetalle.AppendChild(ndKOrdenCompra2)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Nestle_CodigoProducto(ByVal eAccion As AccionesNodo, ByVal valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndKCodigoProducto = xmlCFDI.CreateElement("CodigoProducto")
                        ndKCodigoProducto.InnerText = valor
                    Case AccionesNodo.Cerrar
                        ndKDetalle.AppendChild(ndKCodigoProducto)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Nestle_DescripcionProducto(ByVal eAccion As AccionesNodo, ByVal valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndKDescripcionProducto = xmlCFDI.CreateElement("DescripcionProducto")
                        ndKDescripcionProducto.InnerText = valor
                    Case AccionesNodo.Cerrar
                        ndKDetalle.AppendChild(ndKDescripcionProducto)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Nestle_PrecioUnitario(ByVal eAccion As AccionesNodo, ByVal valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndKPrecioUnitario = xmlCFDI.CreateElement("PrecioUnitario")
                        ndKPrecioUnitario.InnerText = valor
                    Case AccionesNodo.Cerrar
                        ndKDetalle.AppendChild(ndKPrecioUnitario)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Nestle_Cantidad(ByVal eAccion As AccionesNodo, ByVal valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndKCantidad = xmlCFDI.CreateElement("Cantidad")
                        ndKCantidad.InnerText = valor
                    Case AccionesNodo.Cerrar
                        ndKDetalle.AppendChild(ndKCantidad)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Nestle_NumeroGR(ByVal eAccion As AccionesNodo, ByVal valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndKNumeroGR = xmlCFDI.CreateElement("NumeroGR")
                        ndKNumeroGR.InnerText = valor
                    Case AccionesNodo.Cerrar
                        ndKDetalle.AppendChild(ndKNumeroGR)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Nestle_LineaImpuesto(ByVal eAccion As AccionesNodo, ByVal valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndKLineaImpuesto = xmlCFDI.CreateElement("LineaImpuesto")
                        ndKLineaImpuesto.InnerText = valor
                    Case AccionesNodo.Cerrar
                        ndKDetalle.AppendChild(ndKLineaImpuesto)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Nestle_MontoTotal(ByVal eAccion As AccionesNodo, ByVal valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndKMontoTotal = xmlCFDI.CreateElement("MontoTotal")
                        ndKMontoTotal.InnerText = valor
                    Case AccionesNodo.Cerrar
                        ndKDetalle.AppendChild(ndKMontoTotal)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Nestle_RailTruck(ByVal eAccion As AccionesNodo, ByVal valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndKRailTruck = xmlCFDI.CreateElement("RailTruck")
                        ndKRailTruck.InnerText = valor
                    Case AccionesNodo.Cerrar
                        ndKDetalle.AppendChild(ndKRailTruck)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Addenda_Nestle_Comentarios(ByVal eAccion As AccionesNodo, ByVal valor As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndKComentarios = xmlCFDI.CreateElement("Comentarios")
                        ndKComentarios.InnerText = valor
                    Case AccionesNodo.Cerrar
                        ndKDetalle.AppendChild(ndKComentarios)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function ComplementoCartaPorte(ByVal TotalDistRec As String, ByVal IdCCP As String) As Boolean
            Try
                xmlComplementoCartaPorte = New XmlDocument

                xmlComplementoCartaPorte.LoadXml(Funciones.Genericas.LeerEmbebido("BaseComplementoCartaPorte20.xml"))

                Dim child_nodes As XmlNodeList = xmlComplementoCartaPorte.GetElementsByTagName("cartaporte31:CartaPorte")

                For Each child As XmlNode In child_nodes

                    Dim attr1 As XmlAttribute = Nothing
                    attr1 = xmlComplementoCartaPorte.CreateAttribute("TotalDistRec")
                    attr1.Value = TotalDistRec
                    child.Attributes.Append(attr1)

                    Dim attr2 As XmlAttribute = Nothing
                    attr2 = xmlComplementoCartaPorte.CreateAttribute("IdCCP")
                    attr2.Value = IdCCP
                    child.Attributes.Append(attr2)

                Next child

                'Dim attr1 As XmlAttribute = Nothing
                'attr1 = xmlComplementoCartaPorte.CreateAttribute("TotalDistRec")
                'attr1.Value = 11
                'xmlComplementoCartaPorte.Attributes.Append(attr1)
                'TotalDistRec="10"

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function CartaPorte(ByVal eAccion As AccionesNodo) As Boolean

            Dim ndAux As XmlNode

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndCartaPorte = xmlComplementoCartaPorte.DocumentElement
                    Case AccionesNodo.Cerrar
                        ndAux = xmlCFDI.ImportNode(xmlComplementoCartaPorte.DocumentElement, True)

                        ndComplemento.AppendChild(ndAux)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function CartaPorte_Ubicaciones(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndUbicaciones = xmlComplementoCartaPorte.CreateElement("cartaporte31", "Ubicaciones", "http://www.sat.gob.mx/CartaPorte31")
                    Case AccionesNodo.Cerrar
                        ndCartaPorte.AppendChild(ndUbicaciones)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function CartaPorte_UbicacionO(ByVal eAccion As AccionesNodo,
                                                       ByVal TipoUbicacion As String,
                                                       ByVal RFCRemitenteDestinatario As String,
                                                       ByVal NombreRemitenteDestinatario As String,
                                                       ByVal FechaHoraSalidaLlegada As String,
                                                       ByVal DistanciaRecorrida As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndUbicacion = xmlComplementoCartaPorte.CreateElement("cartaporte31", "Ubicacion", "http://www.sat.gob.mx/CartaPorte31")

                        Dim attr1 As XmlAttribute = Nothing
                        attr1 = xmlComplementoCartaPorte.CreateAttribute("TipoUbicacion")
                        attr1.Value = TipoUbicacion
                        ndUbicacion.Attributes.Append(attr1)

                        Dim attr2 As XmlAttribute = Nothing
                        attr2 = xmlComplementoCartaPorte.CreateAttribute("RFCRemitenteDestinatario")
                        attr2.Value = RFCRemitenteDestinatario
                        ndUbicacion.Attributes.Append(attr2)

                        Dim attr3 As XmlAttribute = Nothing
                        attr3 = xmlComplementoCartaPorte.CreateAttribute("NombreRemitenteDestinatario")
                        attr3.Value = NombreRemitenteDestinatario
                        ndUbicacion.Attributes.Append(attr3)

                        Dim attr4 As XmlAttribute = Nothing
                        attr4 = xmlComplementoCartaPorte.CreateAttribute("FechaHoraSalidaLlegada")
                        attr4.Value = FechaHoraSalidaLlegada
                        ndUbicacion.Attributes.Append(attr4)

                        'Dim attr5 As XmlAttribute = Nothing
                        'attr5 = xmlComplementoCartaPorte.CreateAttribute("DistanciaRecorrida")
                        'attr5.Value = DistanciaRecorrida
                        'ndUbicacion.Attributes.Append(attr5)

                    Case AccionesNodo.Cerrar
                        ndUbicaciones.AppendChild(ndUbicacion)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function


        Protected Friend Function CartaPorte_Ubicacion(ByVal eAccion As AccionesNodo,
                                                       ByVal TipoUbicacion As String,
                                                       ByVal RFCRemitenteDestinatario As String,
                                                       ByVal NombreRemitenteDestinatario As String,
                                                       ByVal FechaHoraSalidaLlegada As String,
                                                       ByVal DistanciaRecorrida As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndUbicacion = xmlComplementoCartaPorte.CreateElement("cartaporte31", "Ubicacion", "http://www.sat.gob.mx/CartaPorte31")

                        Dim attr1 As XmlAttribute = Nothing
                        attr1 = xmlComplementoCartaPorte.CreateAttribute("TipoUbicacion")
                        attr1.Value = TipoUbicacion
                        ndUbicacion.Attributes.Append(attr1)

                        Dim attr2 As XmlAttribute = Nothing
                        attr2 = xmlComplementoCartaPorte.CreateAttribute("RFCRemitenteDestinatario")
                        attr2.Value = RFCRemitenteDestinatario
                        ndUbicacion.Attributes.Append(attr2)

                        Dim attr3 As XmlAttribute = Nothing
                        attr3 = xmlComplementoCartaPorte.CreateAttribute("NombreRemitenteDestinatario")
                        attr3.Value = NombreRemitenteDestinatario
                        ndUbicacion.Attributes.Append(attr3)

                        Dim attr4 As XmlAttribute = Nothing
                        attr4 = xmlComplementoCartaPorte.CreateAttribute("FechaHoraSalidaLlegada")
                        attr4.Value = FechaHoraSalidaLlegada
                        ndUbicacion.Attributes.Append(attr4)

                        Dim attr5 As XmlAttribute = Nothing
                        attr5 = xmlComplementoCartaPorte.CreateAttribute("DistanciaRecorrida")
                        attr5.Value = DistanciaRecorrida
                        ndUbicacion.Attributes.Append(attr5)

                    Case AccionesNodo.Cerrar
                        ndUbicaciones.AppendChild(ndUbicacion)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function CartaPorte_Domicilio(ByVal eAccion As AccionesNodo,
                                                       ByVal Calle As String,
                                                       ByVal NumeroExterior As String,
                                                       ByVal Localidad As String,
                                                       ByVal Colonia As String,
                                                       ByVal Municipio As String,
                                                       ByVal Estado As String,
                                                       ByVal Pais As String,
                                                       ByVal CodigoPostal As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndDomicilio = xmlComplementoCartaPorte.CreateElement("cartaporte31", "Domicilio", "http://www.sat.gob.mx/CartaPorte31")

                        Dim attr1 As XmlAttribute = Nothing
                        attr1 = xmlComplementoCartaPorte.CreateAttribute("Calle")
                        attr1.Value = Calle
                        ndDomicilio.Attributes.Append(attr1)

                        Dim attr2 As XmlAttribute = Nothing
                        attr2 = xmlComplementoCartaPorte.CreateAttribute("NumeroExterior")
                        attr2.Value = NumeroExterior
                        ndDomicilio.Attributes.Append(attr2)

                        Dim attr3 As XmlAttribute = Nothing
                        attr3 = xmlComplementoCartaPorte.CreateAttribute("Colonia")
                        attr3.Value = Colonia
                        ndDomicilio.Attributes.Append(attr3)

                        If Not String.IsNullOrEmpty(Localidad) Then
                            Dim attr4 As XmlAttribute = Nothing
                            attr4 = xmlComplementoCartaPorte.CreateAttribute("Localidad")
                            attr4.Value = Localidad
                            ndDomicilio.Attributes.Append(attr4)
                        End If

                        Dim attr5 As XmlAttribute = Nothing
                        attr5 = xmlComplementoCartaPorte.CreateAttribute("Municipio")
                        attr5.Value = Municipio
                        ndDomicilio.Attributes.Append(attr5)

                        Dim attr6 As XmlAttribute = Nothing
                        attr6 = xmlComplementoCartaPorte.CreateAttribute("Estado")
                        attr6.Value = Estado
                        ndDomicilio.Attributes.Append(attr6)

                        Dim attr7 As XmlAttribute = Nothing
                        attr7 = xmlComplementoCartaPorte.CreateAttribute("Pais")
                        attr7.Value = Pais
                        ndDomicilio.Attributes.Append(attr7)

                        Dim attr8 As XmlAttribute = Nothing
                        attr8 = xmlComplementoCartaPorte.CreateAttribute("CodigoPostal")
                        attr8.Value = CodigoPostal
                        ndDomicilio.Attributes.Append(attr8)

                    Case AccionesNodo.Cerrar
                        ndUbicacion.AppendChild(ndDomicilio)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function CartaPorte_Mercancias(ByVal eAccion As AccionesNodo, ByVal PesoBrutoTotal As String, ByVal UnidadPeso As String, ByVal NumTotalMercancias As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndMercancias = xmlComplementoCartaPorte.CreateElement("cartaporte31", "Mercancias", "http://www.sat.gob.mx/CartaPorte31")

                        Dim attr1 As XmlAttribute = Nothing
                        attr1 = xmlComplementoCartaPorte.CreateAttribute("PesoBrutoTotal")
                        attr1.Value = PesoBrutoTotal
                        ndMercancias.Attributes.Append(attr1)

                        Dim attr2 As XmlAttribute = Nothing
                        attr2 = xmlComplementoCartaPorte.CreateAttribute("UnidadPeso")
                        attr2.Value = UnidadPeso
                        ndMercancias.Attributes.Append(attr2)

                        Dim attr3 As XmlAttribute = Nothing
                        attr3 = xmlComplementoCartaPorte.CreateAttribute("NumTotalMercancias")
                        attr3.Value = NumTotalMercancias
                        ndMercancias.Attributes.Append(attr3)

                    Case AccionesNodo.Cerrar
                        ndCartaPorte.AppendChild(ndMercancias)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function CartaPorte_Mercancia(ByVal eAccion As AccionesNodo,
                                                       ByVal BienesTransp As String,
                                                       ByVal Descripcion As String,
                                                       ByVal Cantidad As String,
                                                       ByVal ClaveUnidad As String,
                                                       ByVal Unidad As String,
                                                       ByVal PesoEnKg As String,
                                                       ByVal MaterialPeligroso As String,
                                                       ByVal CveMaterialPeligroso As String,
                                                       ByVal Embalaje As String,
                                                       ByVal DescripEmbalaje As String,
                                                       ByVal U_BXP_MATERIAL As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndMercancia = xmlComplementoCartaPorte.CreateElement("cartaporte31", "Mercancia", "http://www.sat.gob.mx/CartaPorte31")

                        Dim attr1 As XmlAttribute = Nothing
                        attr1 = xmlComplementoCartaPorte.CreateAttribute("BienesTransp")
                        attr1.Value = BienesTransp
                        ndMercancia.Attributes.Append(attr1)

                        Dim attr2 As XmlAttribute = Nothing
                        attr2 = xmlComplementoCartaPorte.CreateAttribute("Descripcion")
                        attr2.Value = Descripcion
                        ndMercancia.Attributes.Append(attr2)

                        Dim attr3 As XmlAttribute = Nothing
                        attr3 = xmlComplementoCartaPorte.CreateAttribute("Cantidad")
                        attr3.Value = Cantidad
                        ndMercancia.Attributes.Append(attr3)

                        Dim attr4 As XmlAttribute = Nothing
                        attr4 = xmlComplementoCartaPorte.CreateAttribute("ClaveUnidad")
                        attr4.Value = ClaveUnidad
                        ndMercancia.Attributes.Append(attr4)

                        Dim attr5 As XmlAttribute = Nothing
                        attr5 = xmlComplementoCartaPorte.CreateAttribute("Unidad")
                        attr5.Value = Unidad
                        ndMercancia.Attributes.Append(attr5)

                        Dim attr6 As XmlAttribute = Nothing
                        attr6 = xmlComplementoCartaPorte.CreateAttribute("PesoEnKg")
                        attr6.Value = PesoEnKg
                        ndMercancia.Attributes.Append(attr6)

                        'If U_BXP_MATERIAL = "0" Then
                        'Else

                        '    If Not String.IsNullOrEmpty(MaterialPeligroso) Then
                        '        Dim attr7 As XmlAttribute = Nothing
                        '        attr7 = xmlComplementoCartaPorte.CreateAttribute("MaterialPeligroso")
                        '        attr7.Value = MaterialPeligroso
                        '        ndMercancia.Attributes.Append(attr7)

                        '        If MaterialPeligroso = "Sí" Then
                        '            Dim attr8 As XmlAttribute = Nothing
                        '            attr8 = xmlComplementoCartaPorte.CreateAttribute("CveMaterialPeligroso")
                        '            attr8.Value = CveMaterialPeligroso
                        '            ndMercancia.Attributes.Append(attr8)

                        '            Dim attr9 As XmlAttribute = Nothing
                        '            attr9 = xmlComplementoCartaPorte.CreateAttribute("Embalaje")
                        '            attr9.Value = Embalaje
                        '            ndMercancia.Attributes.Append(attr9)
                        '        End If
                        '    Else
                        '        Dim attr7 As XmlAttribute = Nothing
                        '        attr7 = xmlComplementoCartaPorte.CreateAttribute("MaterialPeligroso")
                        '        attr7.Value = "No"
                        '        ndMercancia.Attributes.Append(attr7)
                        '    End If

                        'End If
                        'If Not String.IsNullOrEmpty(Embalaje) Then
                        '    Dim attr9 As XmlAttribute = Nothing
                        '    attr9 = xmlComplementoCartaPorte.CreateAttribute("Embalaje")
                        '    attr9.Value = Embalaje
                        '    ndMercancia.Attributes.Append(attr9)
                        'End If

                    Case AccionesNodo.Cerrar
                        ndMercancias.AppendChild(ndMercancia)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function CartaPorte_Autotransporte(ByVal eAccion As AccionesNodo, ByVal PermSCT As String, ByVal NumPermisoSCT As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndAutotransporte = xmlComplementoCartaPorte.CreateElement("cartaporte31", "Autotransporte", "http://www.sat.gob.mx/CartaPorte31")
                        Dim attr1 As XmlAttribute = Nothing
                        attr1 = xmlComplementoCartaPorte.CreateAttribute("PermSCT")
                        attr1.Value = PermSCT
                        ndAutotransporte.Attributes.Append(attr1)

                        Dim attr2 As XmlAttribute = Nothing
                        attr2 = xmlComplementoCartaPorte.CreateAttribute("NumPermisoSCT")
                        attr2.Value = NumPermisoSCT
                        ndAutotransporte.Attributes.Append(attr2)
                    Case AccionesNodo.Cerrar
                        ndMercancias.AppendChild(ndAutotransporte)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function CartaPorte_IdentificacionVehicular(ByVal eAccion As AccionesNodo, ByVal ConfigVehicular As String, ByVal PlacaVM As String, ByVal AnioModeloVM As String, ByVal PesoBrutoVehicular As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndIdentificacionVehicular = xmlComplementoCartaPorte.CreateElement("cartaporte31", "IdentificacionVehicular", "http://www.sat.gob.mx/CartaPorte31")


                        Dim attr1 As XmlAttribute = Nothing
                        attr1 = xmlComplementoCartaPorte.CreateAttribute("ConfigVehicular")
                        attr1.Value = ConfigVehicular
                        ndIdentificacionVehicular.Attributes.Append(attr1)

                        Dim attr2 As XmlAttribute = Nothing
                        attr2 = xmlComplementoCartaPorte.CreateAttribute("PlacaVM")
                        attr2.Value = PlacaVM
                        ndIdentificacionVehicular.Attributes.Append(attr2)

                        Dim attr3 As XmlAttribute = Nothing
                        attr3 = xmlComplementoCartaPorte.CreateAttribute("AnioModeloVM")
                        attr3.Value = AnioModeloVM
                        ndIdentificacionVehicular.Attributes.Append(attr3)

                        Dim attr4 As XmlAttribute = Nothing
                        attr4 = xmlComplementoCartaPorte.CreateAttribute("PesoBrutoVehicular")
                        attr4.Value = PesoBrutoVehicular
                        ndIdentificacionVehicular.Attributes.Append(attr4)

                    Case AccionesNodo.Cerrar
                        ndAutotransporte.AppendChild(ndIdentificacionVehicular)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function CartaPorte_Seguros(ByVal eAccion As AccionesNodo, ByVal AseguraRespCivil As String, ByVal PolizaRespCivil As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndSeguros = xmlComplementoCartaPorte.CreateElement("cartaporte31", "Seguros", "http://www.sat.gob.mx/CartaPorte31")

                        Dim attr1 As XmlAttribute = Nothing
                        attr1 = xmlComplementoCartaPorte.CreateAttribute("AseguraRespCivil")
                        attr1.Value = AseguraRespCivil
                        ndSeguros.Attributes.Append(attr1)

                        Dim attr2 As XmlAttribute = Nothing
                        attr2 = xmlComplementoCartaPorte.CreateAttribute("PolizaRespCivil")
                        attr2.Value = PolizaRespCivil
                        ndSeguros.Attributes.Append(attr2)

                    Case AccionesNodo.Cerrar
                        ndAutotransporte.AppendChild(ndSeguros)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function


        Protected Friend Function CartaPorte_Remolques(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndRemolques = xmlComplementoCartaPorte.CreateElement("cartaporte31", "Remolques", "http://www.sat.gob.mx/CartaPorte31")

                    Case AccionesNodo.Cerrar
                        ndAutotransporte.AppendChild(ndRemolques)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function CartaPorte_Remolque(ByVal eAccion As AccionesNodo, ByVal SubTipoRem As String, ByVal Placa As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndRemolque = xmlComplementoCartaPorte.CreateElement("cartaporte31", "Remolque", "http://www.sat.gob.mx/CartaPorte31")

                        Dim attr1 As XmlAttribute = Nothing
                        attr1 = xmlComplementoCartaPorte.CreateAttribute("SubTipoRem")
                        attr1.Value = SubTipoRem
                        ndRemolque.Attributes.Append(attr1)

                        Dim attr2 As XmlAttribute = Nothing
                        attr2 = xmlComplementoCartaPorte.CreateAttribute("Placa")
                        attr2.Value = Placa
                        ndRemolque.Attributes.Append(attr2)

                    Case AccionesNodo.Cerrar
                        ndRemolques.AppendChild(ndRemolque)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function


        Protected Friend Function CartaPorte_FiguraTransporte(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndFiguraTransporte = xmlComplementoCartaPorte.CreateElement("cartaporte31", "FiguraTransporte", "http://www.sat.gob.mx/CartaPorte31")
                    Case AccionesNodo.Cerrar
                        ndCartaPorte.AppendChild(ndFiguraTransporte)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function CartaPorte_TiposFigura(ByVal eAccion As AccionesNodo,
                                                         ByVal TipoFigura As String,
                                                         ByVal RFCFigura As String,
                                                         ByVal NumLicencia As String,
                                                         ByVal NombreFigura As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndTiposFigura = xmlComplementoCartaPorte.CreateElement("cartaporte31", "TiposFigura", "http://www.sat.gob.mx/CartaPorte31")

                        Dim attr1 As XmlAttribute = Nothing
                        attr1 = xmlComplementoCartaPorte.CreateAttribute("TipoFigura")
                        attr1.Value = TipoFigura
                        ndTiposFigura.Attributes.Append(attr1)

                        Dim attr2 As XmlAttribute = Nothing
                        attr2 = xmlComplementoCartaPorte.CreateAttribute("RFCFigura")
                        attr2.Value = RFCFigura
                        ndTiposFigura.Attributes.Append(attr2)

                        Dim attr3 As XmlAttribute = Nothing
                        attr3 = xmlComplementoCartaPorte.CreateAttribute("NumLicencia")
                        attr3.Value = NumLicencia
                        ndTiposFigura.Attributes.Append(attr3)

                        Dim attr4 As XmlAttribute = Nothing
                        attr4 = xmlComplementoCartaPorte.CreateAttribute("NombreFigura")
                        attr4.Value = NombreFigura
                        ndTiposFigura.Attributes.Append(attr4)

                    Case AccionesNodo.Cerrar
                        ndFiguraTransporte.AppendChild(ndTiposFigura)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function CartaPorte_PartesTransporte(ByVal eAccion As AccionesNodo,
                                                              ByVal ParteTransporte As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndParteTransporte = xmlComplementoCartaPorte.CreateElement("cartaporte31", "PartesTransporte", "http://www.sat.gob.mx/CartaPorte31")

                        Dim attr1 As XmlAttribute = Nothing
                        attr1 = xmlComplementoCartaPorte.CreateAttribute("ParteTransporte")
                        attr1.Value = ParteTransporte
                        ndParteTransporte.Attributes.Append(attr1)

                    Case AccionesNodo.Cerrar
                        ndTiposFigura.AppendChild(ndParteTransporte)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function ComplementoComercioExterior() As Boolean
            Try
                xmlComplementoComercioExterior = New XmlDocument

                xmlComplementoComercioExterior.LoadXml(Funciones.Genericas.LeerEmbebido("BaseComplementoComercioExterior.xml"))



                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function ComercioExterior(ByVal eAccion As AccionesNodo,
                                                   ByVal CertificadoOrigen As String,
                                                   ByVal Incoterm As String,
                                                   ByVal TipoCambioUSD As String,
                                                   ByVal TotalUSD As String,
                                                   ByVal Observaciones As String) As Boolean

            Dim ndAux As XmlNode

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndComercioExterior = xmlComplementoComercioExterior.DocumentElement

                        'CertificadoOrigen

                        Dim attr1 As XmlAttribute = Nothing
                        attr1 = xmlComplementoComercioExterior.CreateAttribute("CertificadoOrigen")
                        attr1.Value = CertificadoOrigen
                        ndComercioExterior.Attributes.Append(attr1)

                        Dim attr2 As XmlAttribute = Nothing
                        attr2 = xmlComplementoComercioExterior.CreateAttribute("Incoterm")
                        attr2.Value = Incoterm
                        ndComercioExterior.Attributes.Append(attr2)

                        Dim attr3 As XmlAttribute = Nothing
                        attr3 = xmlComplementoComercioExterior.CreateAttribute("TipoCambioUSD")
                        attr3.Value = TipoCambioUSD
                        ndComercioExterior.Attributes.Append(attr3)

                        Dim attr4 As XmlAttribute = Nothing
                        attr4 = xmlComplementoComercioExterior.CreateAttribute("TotalUSD")
                        attr4.Value = TotalUSD
                        ndComercioExterior.Attributes.Append(attr4)

                        If Not String.IsNullOrEmpty(Observaciones) Then
                            Dim attr5 As XmlAttribute = Nothing
                            attr5 = xmlComplementoComercioExterior.CreateAttribute("Observaciones")
                            attr5.Value = Observaciones
                            ndComercioExterior.Attributes.Append(attr5)
                            'TipoCambioUSD
                        End If



                    Case AccionesNodo.Cerrar
                        ndAux = xmlCFDI.ImportNode(xmlComplementoComercioExterior.DocumentElement, True)
                        ndComplemento.AppendChild(ndAux)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function ComercioExterior_Emisor(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndComercioExterior_Emisor = xmlComplementoComercioExterior.CreateElement("cce20", "Emisor", "http://www.sat.gob.mx/ComercioExterior20")
                    Case AccionesNodo.Cerrar
                        ndComercioExterior.AppendChild(ndComercioExterior_Emisor)
                End Select


                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function ComercioExterior_Emisor_Domicilio(ByVal eAccion As AccionesNodo,
                                                                    ByVal Calle As String,
                                                                    ByVal NumeroExterior As String,
                                                                    ByVal NumeroInterior As String,
                                                                    ByVal Colonia As String,
                                                                    ByVal Localidad As String,
                                                                    ByVal Municipio As String,
                                                                    ByVal Estado As String,
                                                                    ByVal Pais As String,
                                                                    ByVal CodigoPostal As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndComercioExterior_Emisor_Domicilio = xmlComplementoComercioExterior.CreateElement("cce20", "Domicilio", "http://www.sat.gob.mx/ComercioExterior20")

                        Dim attr1 As XmlAttribute = Nothing
                        attr1 = xmlComplementoComercioExterior.CreateAttribute("Calle")
                        attr1.Value = Calle
                        ndComercioExterior_Emisor_Domicilio.Attributes.Append(attr1)

                        Dim attr2 As XmlAttribute = Nothing
                        attr2 = xmlComplementoComercioExterior.CreateAttribute("NumeroExterior")
                        attr2.Value = NumeroExterior
                        ndComercioExterior_Emisor_Domicilio.Attributes.Append(attr2)

                        If Not String.IsNullOrEmpty(NumeroInterior) Then
                            Dim attr9 As XmlAttribute = Nothing
                            attr9 = xmlComplementoComercioExterior.CreateAttribute("NumeroInterior")
                            attr9.Value = NumeroInterior
                            ndComercioExterior_Emisor_Domicilio.Attributes.Append(attr9)
                        End If

                        Dim attr3 As XmlAttribute = Nothing
                        attr3 = xmlComplementoComercioExterior.CreateAttribute("Colonia")
                        attr3.Value = Colonia
                        ndComercioExterior_Emisor_Domicilio.Attributes.Append(attr3)

                        If Not String.IsNullOrEmpty(Localidad) Then
                            Dim attr4 As XmlAttribute = Nothing
                            attr4 = xmlComplementoComercioExterior.CreateAttribute("Localidad")
                            attr4.Value = Localidad
                            ndComercioExterior_Emisor_Domicilio.Attributes.Append(attr4)
                        End If


                        Dim attr5 As XmlAttribute = Nothing
                        attr5 = xmlComplementoComercioExterior.CreateAttribute("Municipio")
                        attr5.Value = Municipio
                        ndComercioExterior_Emisor_Domicilio.Attributes.Append(attr5)

                        Dim attr6 As XmlAttribute = Nothing
                        attr6 = xmlComplementoComercioExterior.CreateAttribute("Estado")
                        attr6.Value = Estado
                        ndComercioExterior_Emisor_Domicilio.Attributes.Append(attr6)

                        Dim attr7 As XmlAttribute = Nothing
                        attr7 = xmlComplementoComercioExterior.CreateAttribute("Pais")
                        attr7.Value = Pais
                        ndComercioExterior_Emisor_Domicilio.Attributes.Append(attr7)

                        Dim attr8 As XmlAttribute = Nothing
                        attr8 = xmlComplementoComercioExterior.CreateAttribute("CodigoPostal")
                        attr8.Value = CodigoPostal
                        ndComercioExterior_Emisor_Domicilio.Attributes.Append(attr8)

                    Case AccionesNodo.Cerrar
                        ndComercioExterior_Emisor.AppendChild(ndComercioExterior_Emisor_Domicilio)
                End Select


                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function


        Protected Friend Function ComercioExterior_Receptor(ByVal eAccion As AccionesNodo, ByVal NumRegIdTrib As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndComercioExterior_Receptor = xmlComplementoComercioExterior.CreateElement("cce20", "Receptor", "http://www.sat.gob.mx/ComercioExterior20")

                        If Not String.IsNullOrEmpty(NumRegIdTrib) Then
                            Dim attr1 As XmlAttribute = Nothing
                            attr1 = xmlComplementoComercioExterior.CreateAttribute("NumRegIdTrib")
                            attr1.Value = NumRegIdTrib
                            ndComercioExterior_Receptor.Attributes.Append(attr1)
                        End If

                    Case AccionesNodo.Cerrar
                        ndComercioExterior.AppendChild(ndComercioExterior_Receptor)
                End Select


                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function ComercioExterior_DirDestinatario(ByVal eAccion As AccionesNodo, ByVal NumRegIdTrib As String, ByVal Nombre As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndComercioExterior_Destinatario = xmlComplementoComercioExterior.CreateElement("cce20", "Destinatario", "http://www.sat.gob.mx/ComercioExterior20")

                        If Not String.IsNullOrEmpty(NumRegIdTrib) Then
                            Dim attr1 As XmlAttribute = Nothing
                            attr1 = xmlComplementoComercioExterior.CreateAttribute("NumRegIdTrib")
                            attr1.Value = NumRegIdTrib
                            ndComercioExterior_Destinatario.Attributes.Append(attr1)
                        End If

                        If Not String.IsNullOrEmpty(Nombre) Then
                            Dim attr1 As XmlAttribute = Nothing
                            attr1 = xmlComplementoComercioExterior.CreateAttribute("Nombre")
                            attr1.Value = Nombre
                            ndComercioExterior_Destinatario.Attributes.Append(attr1)
                        End If

                    Case AccionesNodo.Cerrar
                        ndComercioExterior.AppendChild(ndComercioExterior_Destinatario)
                End Select


                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function ComercioExterior_DirDestinatario_Domicilio(ByVal eAccion As AccionesNodo,
                                                                    ByVal Calle As String,
                                                                    ByVal NumeroExterior As String,
                                                                    ByVal Colonia As String,
                                                                    ByVal Localidad As String,
                                                                    ByVal Municipio As String,
                                                                    ByVal Estado As String,
                                                                    ByVal Pais As String,
                                                                    ByVal CodigoPostal As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndComercioExterior_Destinatario_Domicilio = xmlComplementoComercioExterior.CreateElement("cce20", "Domicilio", "http://www.sat.gob.mx/ComercioExterior20")

                        Dim attr1 As XmlAttribute = Nothing
                        attr1 = xmlComplementoComercioExterior.CreateAttribute("Calle")
                        attr1.Value = Calle
                        ndComercioExterior_Destinatario_Domicilio.Attributes.Append(attr1)

                        If Not String.IsNullOrEmpty(NumeroExterior) Then
                            Dim attr2 As XmlAttribute = Nothing
                            attr2 = xmlComplementoComercioExterior.CreateAttribute("NumeroExterior")
                            attr2.Value = NumeroExterior
                            ndComercioExterior_Destinatario_Domicilio.Attributes.Append(attr2)
                        End If

                        If Not String.IsNullOrEmpty(Colonia) Then
                            Dim attr3 As XmlAttribute = Nothing
                            attr3 = xmlComplementoComercioExterior.CreateAttribute("Colonia")
                            attr3.Value = Colonia
                            ndComercioExterior_Destinatario_Domicilio.Attributes.Append(attr3)
                        End If



                        If Not String.IsNullOrEmpty(Localidad) Then
                            Dim attr4 As XmlAttribute = Nothing
                            attr4 = xmlComplementoComercioExterior.CreateAttribute("Localidad")
                            attr4.Value = Localidad
                            ndComercioExterior_Destinatario_Domicilio.Attributes.Append(attr4)
                        End If

                        If Not String.IsNullOrEmpty(Municipio) Then
                            Dim attr5 As XmlAttribute = Nothing
                            attr5 = xmlComplementoComercioExterior.CreateAttribute("Municipio")
                            attr5.Value = Municipio
                            ndComercioExterior_Destinatario_Domicilio.Attributes.Append(attr5)
                        End If

                        If Not String.IsNullOrEmpty(Estado) Then
                            Dim attr6 As XmlAttribute = Nothing
                            attr6 = xmlComplementoComercioExterior.CreateAttribute("Estado")
                            attr6.Value = Estado
                            ndComercioExterior_Destinatario_Domicilio.Attributes.Append(attr6)
                        End If


                        Dim attr7 As XmlAttribute = Nothing
                        attr7 = xmlComplementoComercioExterior.CreateAttribute("Pais")
                        attr7.Value = Pais
                        ndComercioExterior_Destinatario_Domicilio.Attributes.Append(attr7)

                        If Not String.IsNullOrEmpty(CodigoPostal) Then
                            Dim attr8 As XmlAttribute = Nothing
                            attr8 = xmlComplementoComercioExterior.CreateAttribute("CodigoPostal")
                            attr8.Value = CodigoPostal
                            ndComercioExterior_Destinatario_Domicilio.Attributes.Append(attr8)
                        End If


                    Case AccionesNodo.Cerrar
                        ndComercioExterior_Destinatario.AppendChild(ndComercioExterior_Destinatario_Domicilio)
                End Select


                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function


        Protected Friend Function ComercioExterior_Receptor_Domicilio(ByVal eAccion As AccionesNodo,
                                                                    ByVal Calle As String,
                                                                    ByVal NumeroExterior As String,
                                                                    ByVal Colonia As String,
                                                                    ByVal Localidad As String,
                                                                    ByVal Municipio As String,
                                                                    ByVal Estado As String,
                                                                    ByVal Pais As String,
                                                                    ByVal CodigoPostal As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndComercioExterior_Receptor_Domicilio = xmlComplementoComercioExterior.CreateElement("cce20", "Domicilio", "http://www.sat.gob.mx/ComercioExterior20")

                        Dim attr1 As XmlAttribute = Nothing
                        attr1 = xmlComplementoComercioExterior.CreateAttribute("Calle")
                        attr1.Value = Calle
                        ndComercioExterior_Receptor_Domicilio.Attributes.Append(attr1)

                        Dim attr2 As XmlAttribute = Nothing
                        attr2 = xmlComplementoComercioExterior.CreateAttribute("NumeroExterior")
                        attr2.Value = NumeroExterior
                        ndComercioExterior_Receptor_Domicilio.Attributes.Append(attr2)

                        Dim attr3 As XmlAttribute = Nothing
                        attr3 = xmlComplementoComercioExterior.CreateAttribute("Colonia")
                        attr3.Value = Colonia
                        ndComercioExterior_Receptor_Domicilio.Attributes.Append(attr3)


                        If Not String.IsNullOrEmpty(Localidad) Then
                            Dim attr4 As XmlAttribute = Nothing
                            attr4 = xmlComplementoComercioExterior.CreateAttribute("Localidad")
                            attr4.Value = Localidad
                            ndComercioExterior_Receptor_Domicilio.Attributes.Append(attr4)
                        End If

                        Dim attr5 As XmlAttribute = Nothing
                        attr5 = xmlComplementoComercioExterior.CreateAttribute("Municipio")
                        attr5.Value = Municipio
                        ndComercioExterior_Receptor_Domicilio.Attributes.Append(attr5)

                        Dim attr6 As XmlAttribute = Nothing
                        attr6 = xmlComplementoComercioExterior.CreateAttribute("Estado")
                        attr6.Value = Estado
                        ndComercioExterior_Receptor_Domicilio.Attributes.Append(attr6)

                        Dim attr7 As XmlAttribute = Nothing
                        attr7 = xmlComplementoComercioExterior.CreateAttribute("Pais")
                        attr7.Value = Pais
                        ndComercioExterior_Receptor_Domicilio.Attributes.Append(attr7)

                        Dim attr8 As XmlAttribute = Nothing
                        attr8 = xmlComplementoComercioExterior.CreateAttribute("CodigoPostal")
                        attr8.Value = CodigoPostal
                        ndComercioExterior_Receptor_Domicilio.Attributes.Append(attr8)

                    Case AccionesNodo.Cerrar
                        ndComercioExterior_Receptor.AppendChild(ndComercioExterior_Receptor_Domicilio)
                End Select


                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function ComercioExterior_Mercancias(ByVal eAccion As AccionesNodo) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndComercioExterior_Mercancias = xmlComplementoComercioExterior.CreateElement("cce20", "Mercancias", "http://www.sat.gob.mx/ComercioExterior20")
                    Case AccionesNodo.Cerrar
                        ndComercioExterior.AppendChild(ndComercioExterior_Mercancias)
                End Select


                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function ComercioExterior_Mercancias_Mercancia(ByVal eAccion As AccionesNodo,
                                                                        ByVal NoIdentificacion As String,
                                                                        ByVal FraccionArancelaria As String,
                                                                        ByVal CantidadAduana As String,
                                                                        ByVal UnidadAduana As String,
                                                                        ByVal ValorUnitarioAduana As String,
                                                                        ByVal ValorDolares As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndComercioExterior_Mercancias_Mercancia = xmlComplementoComercioExterior.CreateElement("cce20", "Mercancia", "http://www.sat.gob.mx/ComercioExterior20")

                        Dim attr1 As XmlAttribute = Nothing
                        attr1 = xmlComplementoComercioExterior.CreateAttribute("NoIdentificacion")
                        attr1.Value = NoIdentificacion
                        ndComercioExterior_Mercancias_Mercancia.Attributes.Append(attr1)

                        Dim attr2 As XmlAttribute = Nothing
                        attr2 = xmlComplementoComercioExterior.CreateAttribute("FraccionArancelaria")
                        attr2.Value = FraccionArancelaria
                        ndComercioExterior_Mercancias_Mercancia.Attributes.Append(attr2)

                        Dim attr3 As XmlAttribute = Nothing
                        attr3 = xmlComplementoComercioExterior.CreateAttribute("CantidadAduana")
                        attr3.Value = CantidadAduana
                        ndComercioExterior_Mercancias_Mercancia.Attributes.Append(attr3)

                        Dim attr4 As XmlAttribute = Nothing
                        attr4 = xmlComplementoComercioExterior.CreateAttribute("UnidadAduana")
                        If UnidadAduana.Length = 1 Then
                            attr4.Value = "0" + UnidadAduana
                        Else
                            attr4.Value = UnidadAduana
                        End If

                        ndComercioExterior_Mercancias_Mercancia.Attributes.Append(attr4)

                        Dim attr5 As XmlAttribute = Nothing
                        attr5 = xmlComplementoComercioExterior.CreateAttribute("ValorUnitarioAduana")
                        attr5.Value = ValorUnitarioAduana
                        ndComercioExterior_Mercancias_Mercancia.Attributes.Append(attr5)

                        Dim attr6 As XmlAttribute = Nothing
                        attr6 = xmlComplementoComercioExterior.CreateAttribute("ValorDolares")
                        attr6.Value = ValorDolares
                        ndComercioExterior_Mercancias_Mercancia.Attributes.Append(attr6)

                    Case AccionesNodo.Cerrar
                        ndComercioExterior_Mercancias.AppendChild(ndComercioExterior_Mercancias_Mercancia)
                End Select


                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function ComercioExterior_Mercancias_Mercancia_DescripcionesEspecificas(ByVal eAccion As AccionesNodo, ByVal Marca As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        If Not String.IsNullOrEmpty(Marca) Then
                            ndComercioExterior_Mercancias_Mercancia_DescripcionesEspecificas = xmlComplementoComercioExterior.CreateElement("cce20", "DescripcionesEspecificas", "http://www.sat.gob.mx/ComercioExterior20")

                            Dim attr1 As XmlAttribute = Nothing
                            attr1 = xmlComplementoComercioExterior.CreateAttribute("Marca")
                            attr1.Value = Marca
                            ndComercioExterior_Mercancias_Mercancia_DescripcionesEspecificas.Attributes.Append(attr1)
                        End If


                    Case AccionesNodo.Cerrar
                        If Not String.IsNullOrEmpty(Marca) Then
                            ndComercioExterior_Mercancias_Mercancia.AppendChild(ndComercioExterior_Mercancias_Mercancia_DescripcionesEspecificas)
                        End If
                End Select


                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function


        Protected Friend Function ComplementoImpuestosLocales() As Boolean
            Try
                xmlComplementoImpuestosLocales = New XmlDocument
                xmlComplementoImpuestosLocales.LoadXml(Funciones.Genericas.LeerEmbebido("BaseComplementoImpuestosLocales.xml"))

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function ImpuestosLocales_TrasladosLocales(ByVal eAccion As AccionesNodo,
                                                                    ByVal ImpLocTrasladado As String,
                                                                    ByVal Importe As String,
                                                                    ByVal TasadeTraslado As String) As Boolean

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir
                        ndImpuestosLocales_TrasladosLocales = xmlComplementoImpuestosLocales.CreateElement("implocal", "TrasladosLocales", "http://www.sat.gob.mx/implocal")

                        Dim attr1 As XmlAttribute = Nothing
                        attr1 = xmlComplementoImpuestosLocales.CreateAttribute("ImpLocTrasladado")
                        attr1.Value = ImpLocTrasladado
                        ndImpuestosLocales_TrasladosLocales.Attributes.Append(attr1)

                        Dim attr2 As XmlAttribute = Nothing
                        attr2 = xmlComplementoImpuestosLocales.CreateAttribute("Importe")
                        attr2.Value = Importe
                        ndImpuestosLocales_TrasladosLocales.Attributes.Append(attr2)

                        Dim attr3 As XmlAttribute = Nothing
                        attr3 = xmlComplementoImpuestosLocales.CreateAttribute("TasadeTraslado")
                        attr3.Value = TasadeTraslado
                        ndImpuestosLocales_TrasladosLocales.Attributes.Append(attr3)

                    Case AccionesNodo.Cerrar
                        ndImpuestosLocales.AppendChild(ndImpuestosLocales_TrasladosLocales)
                End Select


                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function




        Protected Friend Function ImpuestosLocales(ByVal eAccion As AccionesNodo,
                                                   ByVal TotaldeRetenciones As String,
                                                   ByVal TotaldeTraslados As String) As Boolean

            Dim ndAux As XmlNode

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir




                        ndImpuestosLocales = xmlComplementoImpuestosLocales.DocumentElement

                        'CertificadoOrigen

                        Dim attr1 As XmlAttribute = Nothing
                        attr1 = xmlComplementoImpuestosLocales.CreateAttribute("TotaldeRetenciones")
                        attr1.Value = TotaldeRetenciones
                        ndImpuestosLocales.Attributes.Append(attr1)

                        Dim attr2 As XmlAttribute = Nothing
                        attr2 = xmlComplementoImpuestosLocales.CreateAttribute("TotaldeTraslados")
                        attr2.Value = TotaldeTraslados
                        ndImpuestosLocales.Attributes.Append(attr2)

                        'TipoCambioUSD

                    Case AccionesNodo.Cerrar
                        ndAux = xmlCFDI.ImportNode(xmlComplementoImpuestosLocales.DocumentElement, True)
                        ndComplemento.AppendChild(ndAux)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function ComplementoDonatarias() As Boolean
            Try
                xmlComplementoDonatarias = New XmlDocument
                xmlComplementoDonatarias.LoadXml(Funciones.Genericas.LeerEmbebido("BaseComplementoDonatarias.xml"))

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function

        Protected Friend Function Donatarias(ByVal eAccion As AccionesNodo,
                                                   ByVal noAutorizacion As String,
                                                   ByVal fechaAutorizacion As String,
                                                   ByVal leyenda As String) As Boolean

            Dim ndAux As XmlNode

            Try
                Select Case eAccion
                    Case AccionesNodo.Abrir




                        ndDonatarias = xmlComplementoDonatarias.DocumentElement

                        'CertificadoOrigen

                        Dim attr1 As XmlAttribute = Nothing
                        attr1 = xmlComplementoDonatarias.CreateAttribute("noAutorizacion")
                        attr1.Value = noAutorizacion
                        ndDonatarias.Attributes.Append(attr1)

                        Dim attr2 As XmlAttribute = Nothing
                        attr2 = xmlComplementoDonatarias.CreateAttribute("fechaAutorizacion")
                        attr2.Value = CDate(fechaAutorizacion).ToString("yyyy-MM-dd")

                        ndDonatarias.Attributes.Append(attr2)

                        Dim attr3 As XmlAttribute = Nothing
                        attr3 = xmlComplementoDonatarias.CreateAttribute("leyenda")
                        attr3.Value = leyenda
                        ndDonatarias.Attributes.Append(attr3)

                        'TipoCambioUSD

                    Case AccionesNodo.Cerrar
                        ndDonatarias = xmlCFDI.ImportNode(xmlComplementoDonatarias.DocumentElement, True)
                        ndComplemento.AppendChild(ndDonatarias)
                End Select

                Return True
            Catch ex As Exception
                Funciones.Genericas.MostrarMensaje(String.Format("{0}: {1}", MethodBase.GetCurrentMethod.Name.Trim, ex.Message), Variables.Globales.FormasMensajes.BarraEstado, SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                Return False
            End Try
        End Function










#End Region

#Region "Propiedades"
        Protected Friend ReadOnly Property ObtenerXML() As XmlDocument
            Get
                Return xmlCFDI
            End Get
        End Property
#End Region
    End Class
End Namespace
