<?php

namespace App\Support;

use Illuminate\Support\Facades\Route;

/**
 * Catálogo de funcionalidades del sistema (relevamiento "Funcionalidades.pdf" del VB).
 *
 * Es la única fuente de verdad para:
 *   - los accesos de seguridad (tabla accesos: un acceso por funcionalidad, ver `php artisan accesos:sincronizar`)
 *   - el menú lateral (se muestra cada ítem cuya ruta ya existe y que el usuario puede ver)
 *
 * Cada ítem: [codigo, nombre, tipo, form VB de origen, descripción]
 *   tipo  abm | proceso → niveles C (consulta) y M (modificación)
 *         consulta | informe → solo nivel C (no modifican datos)
 * La ruta del menú es "{codigo}.index".
 */
class Catalogo
{
    public const SOLO_CONSULTA = ['consulta', 'informe'];

    /** Funcionalidades que además muestran en el menú un atajo directo al alta ("{codigo}.create"). */
    /** Funcionalidades que se repiten en el menú de otro módulo (en el relevamiento figuran en los dos). */
    public const TAMBIEN_EN = [
        'proveedores' => ['mat-ingreso'],   // "Ingreso de Materia Prima" en Proveedores y "Ingreso de Materiales" en Materiales
    ];

    public const ATAJOS_ALTA = [
        'cotizaciones' => 'Nueva cotización',
        'clientes'     => 'Nuevo cliente',
    ];

    /** Íconos SVG (contenido del <svg>) de cada módulo del menú. */
    private const ICONOS = [
        'pedidos'      => '<path d="M3 7h13v10H3z"/><path d="M16 10h3l2 3v4h-5"/><circle cx="7" cy="18" r="1.6"/><circle cx="17.5" cy="18" r="1.6"/>',
        'obras'        => '<path d="M2 20h20"/><path d="M5 20V9l7-5 7 5v11"/><path d="M10 20v-6h4v6"/>',
        'cotizaciones' => '<path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z"/><path d="M14 3v5h5"/><path d="M9 13h6M9 17h6"/>',
        'clientes'     => '<path d="M4 21V5a2 2 0 0 1 2-2h8a2 2 0 0 1 2 2v16"/><path d="M16 9h2a2 2 0 0 1 2 2v10"/><path d="M2 21h20"/><path d="M8 7h4M8 11h4M8 15h4"/>',
        'facturacion'  => '<path d="M6 2h12v20l-3-2-3 2-3-2-3 2z"/><path d="M9 7h6M9 11h6M9 15h4"/>',
        'proveedores'  => '<circle cx="9" cy="8" r="3.2"/><path d="M3 20c0-3.3 2.7-6 6-6s6 2.7 6 6"/><path d="M16 4.5a3 3 0 0 1 0 6M18 14c2 .7 3.5 2.9 3.5 6"/>',
        'produccion'   => '<path d="M3 21V10l5 3V10l5 3V6l8 4v11z"/><path d="M7 17h2M12 17h2M17 17h2"/>',
        'materiales'   => '<path d="M12 3 3 7.5 12 12l9-4.5z"/><path d="m3 12 9 4.5 9-4.5"/><path d="m3 16.5 9 4.5 9-4.5"/>',
        'personal'     => '<circle cx="12" cy="7" r="4"/><path d="M4 21c0-4.4 3.6-8 8-8s8 3.6 8 8"/>',
        'compras'      => '<circle cx="9" cy="20" r="1.4"/><circle cx="18" cy="20" r="1.4"/><path d="M2 3h3l2.6 12.4a1.5 1.5 0 0 0 1.5 1.1h8.8a1.5 1.5 0 0 0 1.5-1.1L21 7H6"/>',
        'costos'       => '<rect x="4" y="2" width="16" height="20" rx="2"/><path d="M8 6h8M8 11h2M12 11h2M16 11h0M8 15h2M12 15h2M8 19h2M12 19h4M16 15v4"/>',
        'tablas'       => '<rect x="3" y="4" width="18" height="16" rx="2"/><path d="M3 10h18M3 15h18M9 4v16"/>',
        'seguridad'    => '<path d="M12 3 4.5 6v5.5c0 4.6 3.2 8.4 7.5 9.5 4.3-1.1 7.5-4.9 7.5-9.5V6z"/><path d="m9 12 2.2 2.2L15.5 10"/>',
    ];

    /**
     * Módulos del menú, en orden. Los ítems con 'grupo' se muestran bajo ese subtítulo (Consultas, Informes...).
     *
     * @return array<string, array{nombre: string, items: array<int, array>}>
     */
    public static function modulos(): array
    {
        return [
            'pedidos' => ['nombre' => 'Pedidos', 'items' => [
                ['ped-oc',              'Órdenes de compra',            'proceso',  'OrdenC.frm',     'Órdenes de compra de clientes; se generan desde la cotización con el Nº de OC del cliente.'],
                ['ped-remitos',         'Remitos',                      'proceso',  'remitos.frm',    'Emisión de remitos de entrega contra órdenes de compra.'],
                ['ped-remitos-estado',  'Remitos – Cambio de estado',   'proceso',  'RemEdit.frm',    'Marca remitos como facturables o no facturables.'],
                ['ped-devoluciones',    'Devoluciones',                 'proceso',  'Devolucion.frm', 'Devolución de mercadería entregada con remito.'],
                ['ped-con-oc',          'Órdenes de compra',            'consulta', 'BusqOC.frm',     'Consulta de órdenes de compra de clientes.', 'Consultas'],
                ['ped-con-pendientes',  'Artículos pendientes de entrega', 'consulta', 'ocpdtes.frm', 'Ítems de órdenes de compra aún no entregados.', 'Consultas'],
                ['ped-con-remitos',     'Remitos',                      'consulta', 'BusqRem.frm',    'Consulta de remitos emitidos.', 'Consultas'],
                ['ped-con-rem-no-fact', 'Remitos no facturados',        'consulta', 'RemPdtes.frm',   'Remitos pendientes de facturación.', 'Consultas'],
                ['ped-inf-entregas-pdtes',       'Entregas pendientes',          'informe', 'infartp.frm', 'Artículos pendientes de entrega por cliente.', 'Informes'],
                ['ped-inf-entregas-pdtes-fecha', 'Entregas pendientes por fecha', 'informe', 'InfEntM.frm', 'Entregas pendientes ordenadas por fecha de entrega.', 'Informes'],
                ['ped-inf-entregas',             'Entregas realizadas',          'informe', 'InfEnt.frm',  'Remitos entregados en un período.', 'Informes'],
                ['ped-inf-cargas',               'Carga de camiones',            'informe', 'InfCargas.frm', 'Importes de carga de camiones por empleado.', 'Informes'],
                ['ped-inf-mejor-cliente',        'Mejor cliente',                'informe', 'InfMejor.frm', 'Ranking de clientes por importe facturado.', 'Informes'],
                ['ped-inf-mejor-cliente-art',    'Mejor cliente por artículo',   'informe', 'InfMejxA.frm', 'Ranking de clientes para un artículo.', 'Informes'],
            ]],

            'obras' => ['nombre' => 'Obras', 'items' => [
                ['obr-inicio',          'Inicio de obras',              'abm',      'Obras.frm',      'Alta y modificación de obras.'],
                ['obr-fin',             'Finalización de obras',        'proceso',  'ObrasFin.frm',   'Cierre de obras en curso.'],
                ['obr-remitos',         'Remitos por obra',             'proceso',  'RemObra.frm',    'Remitos de artículos y materiales enviados a obras.'],
                ['obr-costo-mo',        'Costo mano de obra',           'abm',      'ObrasCostoMO.frm', 'Costo por hora de la mano de obra en obras.'],
                ['obr-carga-mo',        'Carga de mano de obra',        'proceso',  'ObrasMO.frm',    'Horas trabajadas por empleado en cada obra.'],
                ['obr-inf-costo',       'Costo de obras',               'informe',  'InfCosObra.frm', 'Costo de materiales y mano de obra por obra.', 'Informes'],
                ['obr-inf-mo',          'Mano de obra en obras fuera de producción', 'informe', 'InfMObras.frm', 'Horas de mano de obra cargadas a obras.', 'Informes'],
                ['obr-inf-materiales',  'Materiales entregados en obras', 'informe', 'InfMatOb.frm',  'Artículos y materiales enviados a obras.', 'Informes'],
            ]],

            'cotizaciones' => ['nombre' => 'Cotizaciones', 'items' => [
                ['cotizaciones',        'Cotizaciones',                 'abm',      'frmCotiz.frm',   'Consulta, alta, versiones, modificación, baja e impresión de cotizaciones.'],
                ['cot-seguimiento',     'Seguimiento',                  'proceso',  'SeguimCot.frm',  'Seguimiento y cambio de estado de cotizaciones.'],
            ]],

            'clientes' => ['nombre' => 'Clientes', 'items' => [
                ['clientes',            'Clientes',                     'abm',      'clientes.frm',   'Consulta, alta, modificación, baja e impresión de clientes.'],
                ['fac-clientes-estado', 'Cambio de estado de clientes', 'proceso',  'StCltes.frm',    'Estado de los clientes (normal, moroso, etc.).'],
                ['fac-clientes-listado','Listado de clientes',          'informe',  'InfCltes.frm',   'Listado imprimible de clientes.', 'Informes'],
            ]],

            'facturacion' => ['nombre' => 'Facturación', 'items' => [
                ['fac-facturas',        'Facturas',                     'proceso',  'Facturas.frm',   'Emisión de facturas a clientes.'],
                ['fac-facturas-remito', 'Facturas – Edición del Nº de remito', 'proceso', 'FactRem.frm', 'Corrige el remito asociado a los ítems de una factura.'],
                ['fac-nd',              'Notas de débito',              'proceso',  'nd.frm',         'Emisión de notas de débito a clientes.'],
                ['fac-nc',              'Notas de crédito',             'proceso',  'NC.frm',         'Emisión de notas de crédito a clientes.'],
                ['fac-impresion',       'Impresión de documentos',      'proceso',  'Impresor.frm',   'Impresión de facturas, notas de débito y crédito.'],
                ['fac-anulacion',       'Anulación de documentos impresos', 'proceso', 'AnulDoc.frm', 'Anula documentos ya impresos.'],
                ['fac-eliminacion',     'Eliminación de documentos no impresos', 'proceso', 'BorrDoc.frm', 'Borra documentos aún no impresos.'],
                ['fac-cobranzas',       'Cobranzas',                    'proceso',  'cobranza.frm',   'Recibos de cobranza y aplicación a documentos.'],
                ['fac-depositos',       'Depósitos',                    'proceso',  'deposito.frm',   'Depósitos bancarios de valores en cartera.'],
                ['fac-mov-cuentas',     'Movimientos de cuentas',       'proceso',  'MovCCBco.frm',   'Movimientos entre carteras y cuentas bancarias.'],
                ['fac-ajustes',         'Ajustes de cta. cte.',         'proceso',  'Ajustes.frm',    'Ajustes de la cuenta corriente de clientes.'],
                ['fac-cancelacion',     'Cancelación de documentos',    'proceso',  'CancDoc.frm',    'Imputación de créditos contra débitos de clientes.'],
                ['fac-con-facturas',    'Facturas emitidas',            'consulta', 'BusqFac.frm',    'Consulta de facturas y notas emitidas.', 'Consultas'],
                ['fac-inf-facturacion',     'Facturación',              'informe', 'InfFac.frm',    'Documentos emitidos en un período.', 'Informes'],
                ['fac-inf-cobranza',        'Cobranza',                 'informe', 'InfCob.frm',    'Recibos de cobranza en un período.', 'Informes'],
                ['fac-inf-fact-cob',        'Facturación y cobranza',   'informe', 'InFaCob.frm',   'Facturado y cobrado por cliente.', 'Informes'],
                ['fac-inf-cob-mes',         'Cobranzas del mes',        'informe', 'InfCoMes.frm',  'Detalle de valores cobrados en el mes.', 'Informes'],
                ['fac-inf-ctacte',          'Cta. cte. clientes',       'informe', 'Inforcc.frm',   'Cuenta corriente de clientes.', 'Informes'],
                ['fac-inf-saldos',          'Saldos netos',             'informe', 'SNetos.frm',    'Saldo de cada cliente.', 'Informes'],
                ['fac-inf-pdtes-cobro',     'Facturas pendientes de cobro', 'informe', 'InFacPC.frm', 'Documentos de clientes con saldo.', 'Informes'],
                ['fac-inf-cheques-cartera', 'Cheques en cartera',       'informe', 'InfChq.frm',    'Cheques de terceros en cartera.', 'Informes'],
                ['fac-inf-libro-banco',     'Libro banco',              'informe', 'LibroBco.frm',  'Movimientos de una cuenta bancaria.', 'Informes'],
                ['fac-inf-resumen-bancario','Resumen bancario',         'informe', 'ResBco.frm',    'Resumen de movimientos por cuenta.', 'Informes'],
                ['fac-inf-valores',         'Informe de valores',       'informe', 'InfVal.frm',    'Valores por cartera.', 'Informes'],
                ['fac-inf-iva',             'Informe de IVA',           'informe', 'InfIVA.frm',    'Libro IVA ventas / compras.', 'Informes'],
                ['fac-inf-export-iva',      'Exportar libro IVA ventas','informe', 'ExportIV.frm',  'Exporta el libro IVA ventas a archivo.', 'Informes'],
                ['fac-inf-ventas-terceros', 'Ventas a terceros',        'informe', 'InfVtas.frm',   'Ventas por artículo a clientes externos.', 'Informes'],
                ['fac-inf-consumo-interno', 'Consumo interno',          'informe', 'InfConsI.frm',  'Entregas a la propia empresa.', 'Informes'],
                ['fac-inf-grafico',         'Gráfico de ventas',        'informe', 'GrafVtas.frm',  'Ventas mensuales en gráfico.', 'Informes'],
                ['fac-inf-costo-ventas',    'Costo de ventas del mes',  'informe', 'InfCosVM.frm',  'Costo de lo vendido en el mes.', 'Informes'],
                ['fac-inf-resumen-rem',     'Resumen mensual (por remito)', 'informe', 'ResMes.frm', 'Resumen mensual de ventas por remitos.', 'Informes'],
                ['fac-inf-resumen-fac',     'Resumen mensual (por factura)', 'informe', 'ResMesFA.frm', 'Resumen mensual de ventas por facturas.', 'Informes'],
                ['fac-inf-percepciones',    'Percepciones',             'informe', 'InfPercC.frm',  'Percepciones de IIBB practicadas.', 'Informes'],
                ['fac-inf-retenciones',     'Retenciones',              'informe', 'InfRetC.frm',   'Retenciones sufridas en cobranzas.', 'Informes'],
            ]],

            'proveedores' => ['nombre' => 'Proveedores', 'items' => [
                ['prv-proveedores',     'Proveedores',                  'abm',      'Proveed.frm',    'Consulta, alta, modificación, baja e impresión de proveedores.'],
                ['prv-facturas',        'Facturas',                     'proceso',  'FactPrv.frm',    'Registro de facturas de proveedores.'],
                ['prv-nd',              'Notas de débito',              'proceso',  'NDP.frm',        'Registro de notas de débito de proveedores.'],
                ['prv-nc',              'Notas de crédito',             'proceso',  'NCP.frm',        'Registro de notas de crédito de proveedores.'],
                ['prv-op',              'Órdenes de pago',              'proceso',  'Pagos.frm',      'Órdenes de pago a proveedores.'],
                ['prv-pagos-varios',    'Pagos varios',                 'proceso',  'PagosVs.frm',    'Pagos de conceptos varios.'],
                ['prv-op-directas',     'Órdenes de pago directas',     'proceso',  'OPDirecta.frm',  'Pagos sin factura previa.'],
                ['prv-ajustes',         'Ajustes de cta. cte.',         'proceso',  'AjustesP.frm',   'Ajustes de la cuenta corriente de proveedores.'],
                ['prv-cancelacion',     'Cancelación de documentos',    'proceso',  'CancDocP.frm',   'Imputación de créditos contra débitos de proveedores.'],
                ['prv-con-facturas',    'Facturas recibidas',           'consulta', 'BusqFacP.frm',   'Consulta de comprobantes de proveedores.', 'Consultas'],
                ['prv-inf-facturas',        'Facturas',                 'informe', 'InFacP.frm',    'Comprobantes recibidos en un período.', 'Informes'],
                ['prv-inf-deudas-pagos',    'Deudas y pagos',           'informe', 'InfPago.frm',   'Deudas y pagos por proveedor.', 'Informes'],
                ['prv-inf-ctacte',          'Cta. cte. proveedores',    'informe', 'InfCCP.frm',    'Cuenta corriente de proveedores.', 'Informes'],
                ['prv-inf-pdtes-pago',      'Facturas pendientes de pago', 'informe', 'InFacPP.frm', 'Comprobantes con saldo a pagar.', 'Informes'],
                ['prv-inf-saldos',          'Saldos de proveedores',    'informe', 'SNetosP.frm',   'Saldo de cada proveedor.', 'Informes'],
                ['prv-inf-cheques-emision', 'Cheques por fecha de emisión', 'informe', 'InfChqP.frm', 'Cheques emitidos por fecha de emisión.', 'Informes'],
                ['prv-inf-cheques-vto',     'Cheques por fecha de vencimiento', 'informe', 'InfChqFV.frm', 'Cheques emitidos por fecha de vencimiento.', 'Informes'],
                ['prv-inf-imp-op',          'Impresión de OP',          'informe', 'ImpYaOP.frm',   'Reimpresión de órdenes de pago.', 'Informes'],
                ['prv-inf-imp-opd',         'Impresión de OP directa',  'informe', 'ImpYaOPD.frm',  'Reimpresión de órdenes de pago directas.', 'Informes'],
                ['prv-inf-op',              'Órdenes de pago',          'informe', 'InfOP.frm',     'Órdenes de pago en un período.', 'Informes'],
                ['prv-inf-op-mes',          'Órdenes de pago del mes',  'informe', 'InfOPMes.frm',  'Detalle de valores pagados en el mes.', 'Informes'],
                ['prv-inf-pagos-cobranzas', 'Pagos y cobranzas del mes','informe', 'InfPyC.frm',    'Pagos y cobranzas del mes.', 'Informes'],
                ['prv-inf-mejor',           'Mejor proveedor',          'informe', 'MejorPrv.frm',  'Ranking de proveedores por importe.', 'Informes'],
                ['prv-inf-percepciones',    'Percepciones',             'informe', 'InfPercP.frm',  'Percepciones sufridas en compras.', 'Informes'],
                ['prv-inf-retenciones',     'Retenciones',              'informe', 'InfRetP.frm',   'Retenciones practicadas en pagos.', 'Informes'],
            ]],

            'produccion' => ['nombre' => 'Producción', 'items' => [
                ['pro-tipos',           'Tipos de artículos',           'abm',      'TipArt.frm',     'Tipos de artículos.'],
                ['pro-articulos',       'Artículos',                    'abm',      'Articulos.frm',  'Artículos que fabrica la planta.'],
                ['pro-costos',          'Costos',                       'abm',      'LCostos.frm',    'Listas de costos de artículos y lista activa.'],
                ['pro-ajustes-stock',   'Ajustes de stock',             'proceso',  'Stocks.frm',     'Ajustes de stock de artículos con observaciones.'],
                ['pro-entregas',        'Entrega de mercadería',        'proceso',  null,             'Salida de artículos del stock (pantalla nueva).'],
                ['pro-movimientos',     'Movimientos de stock',         'proceso',  'MovStock.frm',   'Ingresos y egresos de stock de un artículo por motivo (rotura, ensayo, ajuste).'],
                ['pro-produccion',      'Producción diaria',            'proceso',  'prodia.frm',     'Carga de la producción diaria por turno.'],
                ['pro-inf-articulos',       'Lista de artículos',       'informe', 'listart.rpt',   'Listado de artículos.', 'Informes'],
                ['pro-inf-produccion',      'Producción mensual',       'informe', 'InfPMes.frm',   'Producción del mes por artículo y turno.', 'Informes'],
                ['pro-inf-costo-produccion','Costo de producción mensual', 'informe', 'InfCosPM.frm', 'Costo de lo producido en el mes.', 'Informes'],
                ['pro-inf-recupero',        'Recupero de gastos',       'informe', 'InfRecGt.frm',  'Recupero de gastos por producción.', 'Informes'],
                ['pro-inf-stock-historico', 'Stock histórico',          'informe', 'InfSHis.frm',   'Stock de artículos a una fecha.', 'Informes'],
                ['pro-inf-control-stock',   'Control de stock',         'informe', 'CStock.frm',    'Planilla para el control físico de stock.', 'Informes'],
                ['pro-inf-movimientos',     'Movimientos de stock',     'informe', 'InfStock.frm',  'Movimientos de stock en un período.', 'Informes'],
                ['pro-inf-precios',         'Precios de venta',         'informe', 'PciosVta.frm',  'Lista de precios de venta.', 'Informes'],
            ]],

            'materiales' => ['nombre' => 'Materiales', 'items' => [
                ['mat-tipos',           'Tipos de materiales',          'abm',      'TipMat.frm',     'Tipos de materiales.'],
                ['mat-materias-primas', 'Materias primas',              'abm',      'MatPrima.frm',   'Materias primas e insumos.'],
                ['mat-ajustes-stock',   'Ajustes de stock',             'proceso',  'StockMP.frm',    'Ajustes de stock de materias primas.'],
                ['mat-ingreso',         'Ingreso de materia prima',     'proceso',  'RemProv.frm',    'Remitos de proveedores: ingreso de materiales al stock.'],
                ['mat-consumo-diario',  'Consumo diario',               'consulta', 'ConsumoMP.frm',  'Consumo de materiales que surge de la producción diaria.'],
                ['mat-consumo-fechas',  'Consumo entre fechas',         'consulta', 'ConsumoMPPer.frm', 'Consumo de materiales en un período.'],
                ['mat-inf-movimientos',     'Movimiento de materiales', 'informe', 'InfMovMP.frm',  'Movimientos de stock de materiales.', 'Informes'],
                ['mat-inf-stock-historico', 'Stock histórico',          'informe', 'InfSHisMP.frm', 'Stock de materiales a una fecha.', 'Informes'],
            ]],

            'personal' => ['nombre' => 'Personal', 'items' => [
                ['per-personal',        'Personal',                     'abm',      'Empleado.frm',   'Legajos del personal e hijos.'],
                ['per-asistencia',      'Control de asistencia',        'proceso',  'CAsist.frm',     'Registro diario de asistencia.'],
                ['per-inf-asist-mes',       'Asistencia mensual',       'informe', 'InfAMes.frm',   'Planilla mensual de asistencia.', 'Informes'],
                ['per-inf-asist-empleado',  'Asistencia por empleado',  'informe', 'InfAsist.frm',  'Asistencia de un empleado.', 'Informes'],
                ['per-inf-asist-total',     'Asistencia por empleado (totalizado)', 'informe', 'InfAsistT.frm', 'Totales de asistencia por empleado.', 'Informes'],
                ['per-inf-listado',         'Listado de personal',      'informe', 'InfPers.frm',   'Listado del personal.', 'Informes'],
                ['per-inf-talles',          'Talles',                   'informe', 'emptalle.rpt',  'Talles de ropa del personal.', 'Informes'],
            ]],

            'compras' => ['nombre' => 'Compras', 'items' => [
                ['cmp-oc',              'Orden de compra',              'proceso',  'Compras\frmOC.frm',  'Órdenes de compra a proveedores.'],
                ['cmp-con-oc',          'Consulta de OC',               'consulta', 'Compras\BusqOC.frm', 'Consulta de órdenes de compra a proveedores.'],
            ]],

            'costos' => ['nombre' => 'Costos', 'items' => [
                ['cos-clasificar',      'Clasificar artículos',         'proceso',  'frmClasArt.frm', 'Asigna el tipo de costeo a cada artículo.'],
                ['cos-listado',         'Listado de artículos',         'informe',  'rptArtic.frm',   'Listado de artículos con su costo.'],
                ['cos-materiales',      'Materiales e insumos',         'abm',      'frmMaterial.frm','Precios y fórmulas de costo de materiales e insumos.'],
                ['cos-mano-obra',       'Mano de obra',                 'abm',      'frmCostoMO.frm', 'Costo de mano de obra por tipo de artículo.'],
                ['cos-mano-obra-global','Mano de obra accesorios (global)', 'abm',  'frmHorasMO.frm', 'Costo global de mano de obra de accesorios.'],
                ['cos-computo',         'Cómputo de costos (accesorios)', 'proceso','frmAnclajes.frm y similares', 'Anclajes, barrales, bases, cenefas, crucetas, dados, lajas, ménsulas, mojones, perfiles, pilares, plataformas, postes, tapas, vigas y vigas puente.', 'Cómputo de costos'],
                ['cos-computo-columnas','Columnas, Doble T y Módulos',  'proceso',  'frmComputo.frm, frmDobleT9/10.frm, frmModulos.frm', 'Cómputo de costos de columnas, Doble T-9, Doble T-10 y módulos.', 'Cómputo de costos'],
                ['cos-computo-vinculos','Vínculos',                     'proceso',  'frmVinculos.frm','Cómputo de costos de vínculos.', 'Cómputo de costos'],
                ['cos-computo-hormigon','Hormigón elaborado',           'proceso',  'frmHormElab.frm','Cómputo de costos de hormigón elaborado.', 'Cómputo de costos'],
                ['cos-inf-produccion',  'Costos de producción mensual', 'informe',  'Costos\InfCosPM.frm', 'Informe de costos de producción mensual.', 'Informes'],
            ]],

            'tablas' => ['nombre' => 'Tablas', 'items' => [
                ['tab-sucursales',      'Sucursales',                   'abm', 'Sucursal.frm',  'Puntos de venta y numeración de comprobantes.'],
                ['tab-cuentas-bancarias','Cuentas bancarias',           'abm', 'Bancos.frm',    'Bancos y cuentas bancarias.'],
                ['tab-carteras',        'Carteras',                     'abm', 'carteras.frm',  'Carteras de valores (caja, cheques, bancos).'],
                ['tab-saldos-carteras', 'Saldos de carteras',           'proceso', 'SdosBco.frm', 'Saldos iniciales de las carteras bancarias.'],
                ['tab-cuentas-contables','Cuentas contables',           'abm', 'CtasCont.frm',  'Plan de cuentas.'],
                ['tab-formas-pago',     'Formas de pago',               'abm', 'fpago.frm',     'Formas de pago.'],
                ['tab-iva',             'IVA',                          'abm', 'iva.frm',       'Condiciones frente al IVA.'],
                ['tab-obras-sociales',  'Obras sociales',               'abm', 'OSocial.frm',   'Obras sociales.'],
                ['tab-afjp',            'AFJP',                         'abm', 'Afjp.frm',      'AFJP.'],
                ['tab-transportistas',  'Transportistas',               'abm', 'Transport.frm', 'Transportistas.'],
                ['tab-ciudades',        'Ciudades',                     'abm', 'Ciudad.frm',    'Ciudades y códigos postales.'],
                ['tab-provincias',      'Provincias',                   'abm', 'Provinc.frm',   'Provincias.'],
                ['tab-estado-civil',    'Estado civil',                 'abm', 'ESTCIVIL.frm',  'Estados civiles.'],
                ['tab-turnos',          'Turnos',                       'abm', 'Turnos.frm',    'Turnos de producción.'],
                ['tab-sobres-clientes', 'Sobres de clientes',           'informe', 'Sobres.frm',  'Impresión de sobres / etiquetas de clientes.'],
                ['tab-sobres-proveedores','Sobres de proveedores',      'informe', 'SobresP.frm', 'Impresión de sobres / etiquetas de proveedores.'],
            ]],

            'seguridad' => ['nombre' => 'Seguridad', 'items' => [
                ['usuarios',            'Usuarios',                     'abm', null, 'ABM de usuarios y asignación de perfiles.'],
                ['perfiles',            'Perfiles',                     'abm', null, 'ABM de perfiles, sus accesos y sus usuarios.'],
                ['accesos',             'Accesos',                      'abm', null, 'ABM de los accesos (opciones del menú).'],
            ]],
        ];
    }

    /** Ítems con claves: codigo, nombre, tipo, vb, descripcion, grupo, modulo, modulo_nombre, orden, ruta, solo_consulta. */
    public static function items(): array
    {
        $items = [];
        $m = 0;
        foreach (self::modulos() as $clave => $mod) {
            $m++;
            foreach ($mod['items'] as $i => $it) {
                [$codigo, $nombre, $tipo, $vb, $desc] = $it;
                $items[$codigo] = [
                    'codigo'        => $codigo,
                    'nombre'        => $nombre,
                    'tipo'          => $tipo,
                    'vb'            => $vb,
                    'descripcion'   => $desc,
                    'grupo'         => $it[5] ?? null,
                    'modulo'        => $clave,
                    'modulo_nombre' => $mod['nombre'],
                    'orden'         => $m * 100 + $i,
                    'ruta'          => "{$codigo}.index",
                    'solo_consulta' => in_array($tipo, self::SOLO_CONSULTA, true),
                ];
            }
        }

        return $items;
    }

    public static function codigos(): array
    {
        return array_keys(self::items());
    }

    public static function item(string $codigo): ?array
    {
        return self::items()[$codigo] ?? null;
    }

    /**
     * Si la funcionalidad ya tiene pantalla (ruta "{codigo}.index"). Las que todavía no se migraron
     * (p. ej. Facturación y cuentas corrientes de Proveedores) quedan en el catálogo pero no se asignan en los perfiles.
     * Un código que no está en el catálogo (acceso creado a mano) se considera disponible.
     */
    public static function disponible(?string $codigo): bool
    {
        $it = $codigo === null ? null : self::item($codigo);

        return $it === null || Route::has($it['ruta']);
    }

    public static function icono(string $modulo): string
    {
        return self::ICONOS[$modulo] ?? self::ICONOS['tablas'];
    }

    /**
     * Menú para un usuario: módulos con los ítems ya migrados (ruta existente) que puede ver.
     * Los ítems se agrupan por subtítulo (null = sin subtítulo).
     */
    public static function menuPara($user): array
    {
        $menu = [];
        $modulos = self::modulos();
        foreach (self::items() as $it) {   // los ítems ya vienen en el orden de los módulos
            if (! Route::has($it['ruta']) || ! $user->puedeVer($it['codigo'])) {
                continue;
            }
            $menu[$it['modulo']]['nombre'] ??= $modulos[$it['modulo']]['nombre'];
            $menu[$it['modulo']]['grupos'][$it['grupo'] ?? ''][] = $it;
        }
        // Funcionalidades que también se muestran en el menú de otro módulo (mismo acceso)
        foreach (self::TAMBIEN_EN as $modulo => $codigos) {
            foreach ($codigos as $c) {
                $it = self::item($c);
                if ($it && isset($menu[$modulo]) && Route::has($it['ruta']) && $user->puedeVer($c)) {
                    $menu[$modulo]['grupos'][''][] = $it;
                }
            }
        }

        // Respetar el orden de módulos del catálogo
        return array_replace(array_intersect_key(array_fill_keys(array_keys($modulos), null), $menu), $menu);
    }
}
