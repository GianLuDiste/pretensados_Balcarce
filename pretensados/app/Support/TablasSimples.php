<?php

namespace App\Support;

use Illuminate\Support\Facades\DB;

/**
 * Definiciones de los ABM simples (formularios VB con Combo1 "(nuevo)" + campos + Grabo/Verifico).
 * Los atiende App\Http\Controllers\TablaController con vistas genéricas (resources/views/tablas).
 *
 * Clave = código de acceso (App\Support\Catalogo). Por tabla:
 *   tabla, pk, pk_manual (el código lo carga el usuario), url, titulo, singular, vb, orden, buscar,
 *   campos: columna => [label, tipo (texto|entero|decimal|select|check|fecha), max, requerido, unico, mayus,
 *                       opciones (array valor => texto | ['tabla','valor','texto']), listar, ayuda, defecto]
 *   fijos: columna => valor que se graba siempre        calculados: columna => fn(array $datos) => valor
 *   editable: fn(object $fila) => bool (si es false, la fila es de solo lectura)
 *   vista: 'ficha' = lista a la izquierda y ficha de alta/edición a la derecha en la misma pantalla (tablas de código + descripción)
 *   uso_label: título de la columna que cuenta en cuántos registros se usa cada fila (por defecto "En uso")
 *   referencias: tabla => columna (si la fila se usa ahí, no se puede eliminar; en el VB Verifico() estaba vacío)
 */
class TablasSimples
{
    private const CIUDADES   = ['tabla' => 'ciudades', 'valor' => 'CODIGO', 'texto' => 'DESCRIPCION'];
    private const PROVINCIAS = ['tabla' => 'provincias', 'valor' => 'CODIGO', 'texto' => 'DESCRIPCION'];
    private const IVA        = ['tabla' => 'iva', 'valor' => 'CODIGO', 'texto' => 'DESCRIPCION'];

    public const CLASES_CARTERA = [
        'XP' => 'XP = Cta. cte. proveedores', 'XC' => 'XC = Cta. cte. clientes', 'V' => 'V = Valores recibidos',
        'C' => 'C = Cheques emitidos', 'B' => 'B = Imputación a bancos', 'E' => 'E = Efectivo',
        'I' => 'I = Interdepósitos', 'D' => 'D = Documentos a cobrar', 'O' => 'O = Obligaciones a pagar',
    ];

    public static function todas(): array
    {
        $codigoDescripcion = fn (string $tabla, string $titulo, string $singular, string $vb, array $refs = [], string $label = 'Descripción') => [
            'tabla' => $tabla, 'pk' => 'CODIGO', 'titulo' => $titulo, 'singular' => $singular, 'vb' => $vb,
            'orden' => 'DESCRIPCION', 'buscar' => ['DESCRIPCION'], 'vista' => 'ficha',
            'campos' => ['DESCRIPCION' => ['label' => $label, 'max' => 50, 'requerido' => true, 'unico' => true, 'mayus' => true, 'listar' => true]],
            'referencias' => $refs,
        ];

        $razonSocial = [   // Transportistas y Proveedores: mismos campos que Clientes
            'RAZON-SOCIAL' => ['label' => 'Razón social', 'max' => 100, 'requerido' => true, 'unico' => true, 'mayus' => true, 'listar' => true],
            'DIRECCION'    => ['label' => 'Dirección', 'max' => 50],
            'TELEFONO'     => ['label' => 'Teléfono', 'max' => 20, 'listar' => true],
            'FAX'          => ['label' => 'Fax', 'max' => 20],
            'LOCALIDAD'    => ['label' => 'Localidad', 'tipo' => 'select', 'opciones' => self::CIUDADES, 'requerido' => true, 'listar' => true],
            'COD-POSTAL'   => ['label' => 'Código postal', 'tipo' => 'entero', 'defecto' => 0],
            'PROVINCIA'    => ['label' => 'Provincia', 'tipo' => 'select', 'opciones' => self::PROVINCIAS, 'requerido' => true],
            'IVA'          => ['label' => 'Condición de IVA', 'tipo' => 'select', 'opciones' => self::IVA, 'requerido' => true],
            'CUIT'         => ['label' => 'CUIT', 'max' => 20, 'listar' => true],
            'CONTACTO'     => ['label' => 'Contacto', 'max' => 50, 'listar' => true],
            'E-MAIL'       => ['label' => 'E-mail', 'max' => 50],
        ];

        return [
            // ---------------- Tablas ----------------
            'tab-sucursales' => [
                'tabla' => 'sucursales', 'pk' => 'CODIGO', 'titulo' => 'Sucursales', 'singular' => 'sucursal', 'vb' => 'Sucursal.frm',
                'orden' => 'DESCRIPCION', 'buscar' => ['DESCRIPCION'],
                'campos' => [
                    'DESCRIPCION' => ['label' => 'Sucursal (punto de venta)', 'tipo' => 'entero', 'requerido' => true, 'unico' => true, 'listar' => true, 'formato' => '%04d',
                        'ayuda' => 'Número de punto de venta (se guarda con 4 dígitos, ej.: 0001).'],
                    'FACA' => ['label' => 'Próximo Nº factura A', 'tipo' => 'entero', 'requerido' => true, 'listar' => true, 'defecto' => 0],
                    'FACB' => ['label' => 'Próximo Nº factura B', 'tipo' => 'entero', 'requerido' => true, 'listar' => true, 'defecto' => 0],
                    'FACX' => ['label' => 'Próximo Nº factura X', 'tipo' => 'entero', 'requerido' => true, 'listar' => true, 'defecto' => 0],
                    'NDA'  => ['label' => 'Próximo Nº N. débito A', 'tipo' => 'entero', 'defecto' => 0],
                    'NDB'  => ['label' => 'Próximo Nº N. débito B', 'tipo' => 'entero', 'defecto' => 0],
                    'NDX'  => ['label' => 'Próximo Nº N. débito X', 'tipo' => 'entero', 'defecto' => 0],
                    'NCA'  => ['label' => 'Próximo Nº N. crédito A', 'tipo' => 'entero', 'defecto' => 0],
                    'NCB'  => ['label' => 'Próximo Nº N. crédito B', 'tipo' => 'entero', 'defecto' => 0],
                    'NCX'  => ['label' => 'Próximo Nº N. crédito X', 'tipo' => 'entero', 'defecto' => 0],
                ],
                'referencias' => ['facturas' => 'SUCURSAL'],
            ],
            'tab-cuentas-bancarias' => $codigoDescripcion('bancos', 'Cuentas bancarias', 'cuenta bancaria', 'Bancos.frm',
                ['carteras' => 'BANCO', 'movimientos items' => 'BANCO'], 'Banco / cuenta'),
            'tab-carteras' => [
                'tabla' => 'carteras', 'pk' => 'CODIGO', 'titulo' => 'Carteras', 'singular' => 'cartera', 'vb' => 'carteras.frm',
                'orden' => 'DESCRIPCION', 'buscar' => ['DESCRIPCION'],
                'campos' => [
                    'DESCRIPCION'  => ['label' => 'Nombre', 'max' => 50, 'requerido' => true, 'unico' => true, 'mayus' => true, 'listar' => true],
                    'CLASE'        => ['label' => 'Clase', 'tipo' => 'select', 'opciones' => self::CLASES_CARTERA, 'requerido' => true, 'listar' => true],
                    'BANCO'        => ['label' => 'Banco', 'tipo' => 'select', 'opciones' => ['tabla' => 'bancos', 'valor' => 'CODIGO', 'texto' => 'DESCRIPCION'], 'requerido' => true, 'listar' => true],
                    'CTA-CONTABLE' => ['label' => 'Cuenta contable', 'tipo' => 'select', 'opciones' => ['tabla' => 'cuentas contables', 'valor' => 'CODIGO', 'texto' => 'DESCRIPCION'], 'requerido' => true, 'listar' => true],
                ],
                'fijos' => ['EDITABLE' => 'S'],
                // XP / XC / I no exigen banco en los movimientos; el resto sí (Grabo del VB)
                'calculados' => ['EXIGE-BANCO' => fn ($d) => in_array($d['CLASE'], ['XP', 'XC', 'I'], true) ? 'N' : 'S'],
                'editable' => fn ($fila) => ($fila->EDITABLE ?? 'S') === 'S',
                'aviso_no_editable' => 'Es una cartera del sistema: no se puede modificar ni eliminar.',
                'referencias' => ['movimientos items' => 'CARTERA'],
            ],
            'tab-cuentas-contables' => [
                'tabla' => 'cuentas contables', 'pk' => 'CODIGO', 'pk_manual' => true, 'pk_label' => 'Código', 'pk_max' => 50,
                'titulo' => 'Cuentas contables', 'singular' => 'cuenta contable', 'vb' => 'CtasCont.frm', 'vista' => 'ficha',
                'orden' => 'CODIGO', 'buscar' => ['CODIGO', 'DESCRIPCION'],
                'campos' => ['DESCRIPCION' => ['label' => 'Descripción', 'max' => 50, 'requerido' => true, 'unico' => true, 'mayus' => true, 'listar' => true]],
                'referencias' => ['carteras' => 'CTA-CONTABLE', 'cta cte' => 'CUENTA-CONT', 'cta cte prv' => 'CUENTA-CONT', 'movimientos items' => 'CTA-CONTABLE'],
            ],
            'tab-formas-pago' => $codigoDescripcion('formas de pago', 'Formas de pago', 'forma de pago', 'fpago.frm',
                ['cotizaciones' => 'IdForma_Pago', 'ordenes compra' => 'FORMA-PAGO']),
            'tab-iva' => $codigoDescripcion('iva', 'Condiciones de IVA', 'condición de IVA', 'iva.frm',
                ['clientes' => 'IVA', 'proveedores' => 'IVA', 'transportistas' => 'IVA', 'facturas prv' => 'IVA']),
            'tab-obras-sociales' => $codigoDescripcion('obra social', 'Obras sociales', 'obra social', 'OSocial.frm', ['empleados' => 'OBRA-SOCIAL']),
            'tab-afjp' => $codigoDescripcion('afjp', 'AFJP', 'AFJP', 'Afjp.frm', ['empleados' => 'AFJP']),
            'tab-transportistas' => [
                'tabla' => 'transportistas', 'pk' => 'CODIGO', 'titulo' => 'Transportistas', 'singular' => 'transportista', 'vb' => 'Transport.frm',
                'orden' => 'RAZON-SOCIAL', 'buscar' => ['RAZON-SOCIAL', 'CUIT', 'CONTACTO'],
                'campos' => $razonSocial,
                'referencias' => ['remitos' => 'TRANSPORTISTA', 'remitos_obras' => 'TRANSPORTISTA'],
            ],
            'tab-ciudades' => [
                'tabla' => 'ciudades', 'pk' => 'CODIGO', 'titulo' => 'Ciudades', 'singular' => 'ciudad', 'vb' => 'Ciudad.frm',
                'orden' => 'DESCRIPCION', 'buscar' => ['DESCRIPCION'],
                'campos' => [
                    'DESCRIPCION' => ['label' => 'Nombre', 'max' => 50, 'requerido' => true, 'unico' => true, 'mayus' => true, 'listar' => true],
                    'COD-POST'    => ['label' => 'Código postal', 'tipo' => 'entero', 'requerido' => true, 'listar' => true],
                ],
                'referencias' => ['clientes' => 'LOCALIDAD', 'proveedores' => 'LOCALIDAD', 'transportistas' => 'LOCALIDAD'],
            ],
            'tab-provincias' => $codigoDescripcion('provincias', 'Provincias', 'provincia', 'Provinc.frm',
                ['clientes' => 'PROVINCIA', 'proveedores' => 'PROVINCIA', 'transportistas' => 'PROVINCIA'], 'Nombre'),
            'tab-estado-civil' => $codigoDescripcion('estado civil', 'Estado civil', 'estado civil', 'ESTCIVIL.frm', ['empleados' => 'EST-CIVIL']),
            'tab-turnos' => [
                'tabla' => 'turnos', 'pk' => 'CODIGO', 'pk_manual' => true, 'pk_label' => 'Código', 'pk_max' => 3,
                'titulo' => 'Turnos', 'singular' => 'turno', 'vb' => 'Turnos.frm', 'vista' => 'ficha', 'uso_label' => 'Empleados',
                'orden' => 'CODIGO', 'buscar' => ['CODIGO', 'DESCRIPCION'],
                'campos' => ['DESCRIPCION' => ['label' => 'Descripción', 'max' => 50, 'requerido' => true, 'unico' => true, 'mayus' => true, 'listar' => true]],
                'referencias' => ['empleados' => 'TURNO'],
            ],

            // ---------------- Producción / Materiales ----------------
            'pro-tipos' => ['orden' => 'CODIGO', 'uso_label' => 'Artículos'] + $codigoDescripcion('tipos de articulo', 'Tipos de artículos', 'tipo de artículo', 'TipArt.frm', ['articulos' => 'TIPO']),
            'mat-tipos' => ['uso_label' => 'Materiales'] + $codigoDescripcion('tipos de material', 'Tipos de materiales', 'tipo de material', 'TipMat.frm', ['materiales' => 'TIPO']),
            'pro-articulos' => [
                'tabla' => 'articulos', 'pk' => 'CODIGO', 'titulo' => 'Artículos', 'singular' => 'artículo', 'vb' => 'Articulos.frm',
                'orden' => 'IDENTIFICACION', 'buscar' => ['IDENTIFICACION', 'DESCRIPCION'],
                'campos' => [
                    'IDENTIFICACION' => ['label' => 'Identificación', 'max' => 50, 'requerido' => true, 'unico' => true, 'mayus' => true, 'listar' => true],
                    'DESCRIPCION'    => ['label' => 'Descripción', 'max' => 50, 'listar' => true],
                    'TIPO'           => ['label' => 'Tipo de artículo', 'tipo' => 'select', 'opciones' => ['tabla' => 'tipos de articulo', 'valor' => 'CODIGO', 'texto' => 'DESCRIPCION'], 'requerido' => true, 'listar' => true],
                    'COSTO'          => ['label' => 'Costo', 'tipo' => 'decimal', 'defecto' => 0, 'listar' => true],
                ],
                // Grabo(): Artic("LISTA-ACT") = gListaC (lista de costos activa al grabar)
                'calculados' => ['LISTA-ACT' => fn ($d) => (int) DB::table('costos')->where('ACTIVA', 'S')->value('CODIGO')],
                'referencias' => ['costos items' => 'ARTICULO', 'stocks' => 'ARTICULO', 'stock_art_mov' => 'ARTICULO', 'remitos items' => 'ARTICULO',
                    'cotizaciones_items' => 'Articulo', 'facturas items' => 'ARTICULO', 'produccion diaria' => 'ARTICULO', 'oc items' => 'ARTICULO',
                    'articulos_insumos' => 'ARTICULO'],
            ],
            'mat-materias-primas' => [
                'tabla' => 'materiales', 'pk' => 'CODIGO', 'titulo' => 'Materias primas', 'singular' => 'materia prima', 'vb' => 'MatPrima.frm',
                'orden' => 'DESCRIPCION', 'buscar' => ['DESCRIPCION'],
                'campos' => [
                    'DESCRIPCION' => ['label' => 'Descripción', 'max' => 50, 'requerido' => true, 'unico' => true, 'mayus' => true, 'listar' => true],
                    'TIPO'        => ['label' => 'Tipo de material', 'tipo' => 'select', 'opciones' => ['tabla' => 'tipos de material', 'valor' => 'CODIGO', 'texto' => 'DESCRIPCION'], 'listar' => true],
                    'IdUnidad'    => ['label' => 'Unidad', 'tipo' => 'select', 'opciones' => ['tabla' => 'unidades', 'valor' => 'IdUnidad', 'texto' => 'Descripcion'], 'listar' => true],
                    // TraigoDatos del VB muestra Pcio_Costo (el costo vigente que usa Costos); COSTO quedó en desuso
                    'Pcio_Costo'  => ['label' => 'Costo', 'tipo' => 'decimal', 'defecto' => 0, 'listar' => true],
                ],
                'referencias' => ['stock_mp_mov' => 'MATERIAL', 'remitos prv items' => 'MATERIAL', 'articulos_insumos' => 'MATERIAL',
                    'remitos_obras_items' => 'Material', 'facturas items' => 'MATERIAL'],
            ],

            // ---------------- Obras ----------------
            'obr-inicio' => [
                'tabla' => 'obras', 'pk' => 'IdObra', 'titulo' => 'Obras', 'singular' => 'obra', 'vb' => 'Obras.frm', 'url' => 'obras/obras',
                'contador' => ['contador_obras', 'ULTIMO'],
                'orden' => 'IdObra', 'buscar' => ['Descripcion'],
                'campos' => [
                    'Descripcion'  => ['label' => 'Descripción / detalle', 'max' => 50, 'requerido' => true, 'listar' => true],
                    'Fecha_inicio' => ['label' => 'Fecha de inicio', 'tipo' => 'fecha', 'requerido' => true, 'listar' => true, 'defecto' => now()->toDateString()],
                    'Fecha_fin'    => ['label' => 'Fecha de fin', 'tipo' => 'fecha', 'solo_lectura' => true, 'listar' => true],
                    'Estado'       => ['label' => 'Estado', 'tipo' => 'select', 'opciones' => ['I' => 'Iniciada', 'F' => 'Finalizada'], 'solo_lectura' => true, 'listar' => true],
                ],
                'fijos_alta' => ['Estado' => 'I'],
                'referencias' => ['remitos_obras' => 'IdObra', 'obras_detalle_mo' => 'IdObra'],
            ],
            'obr-fin' => [
                'tabla' => 'obras', 'pk' => 'IdObra', 'titulo' => 'Finalización de obras', 'singular' => 'obra', 'vb' => 'ObrasFin.frm', 'url' => 'obras/finalizacion',
                'alta' => false, 'baja' => false,
                'orden' => 'IdObra', 'buscar' => ['Descripcion'],
                'campos' => [
                    'Descripcion'  => ['label' => 'Descripción / detalle', 'solo_lectura' => true, 'listar' => true],
                    'Fecha_inicio' => ['label' => 'Fecha de inicio', 'tipo' => 'fecha', 'solo_lectura' => true, 'listar' => true],
                    'Fecha_fin'    => ['label' => 'Fecha de fin', 'tipo' => 'fecha', 'listar' => true,
                        'ayuda' => 'Con fecha de fin la obra queda FINALIZADA; si se borra la fecha vuelve a INICIADA.'],
                    'Estado'       => ['label' => 'Estado', 'tipo' => 'select', 'opciones' => ['I' => 'Iniciada', 'F' => 'Finalizada'], 'solo_lectura' => true, 'listar' => true],
                ],
                'calculados' => ['Estado' => fn ($d) => $d['Fecha_fin'] ? 'F' : 'I'],
                'referencias' => [],
            ],

            // ---------------- Personal ----------------
            'per-personal' => [
                'tabla' => 'empleados', 'pk' => 'CODIGO', 'titulo' => 'Personal', 'singular' => 'empleado', 'vb' => 'Empleado.frm + Hijos.frm',
                'url' => 'personal/legajos', 'orden' => 'DESCRIPCION', 'buscar' => ['DESCRIPCION', 'NRO-DOC', 'CUIL'],
                'campos' => [
                    'DESCRIPCION'    => ['label' => 'Apellido y nombre', 'max' => 50, 'requerido' => true, 'unico' => true, 'mayus' => true, 'listar' => true],
                    'TURNO'          => ['label' => 'Turno', 'tipo' => 'select', 'opciones' => ['tabla' => 'turnos', 'valor' => 'CODIGO', 'texto' => 'DESCRIPCION'], 'requerido' => true, 'listar' => true],
                    'DOMICILIO'      => ['label' => 'Domicilio', 'max' => 50],
                    'TELEFONO'       => ['label' => 'Teléfono', 'max' => 20, 'listar' => true],
                    'FEC-NACIM'      => ['label' => 'Fecha de nacimiento', 'tipo' => 'fecha'],
                    'TIPO-DOC'       => ['label' => 'Tipo de documento', 'tipo' => 'select', 'opciones' => ['tabla' => 'tipo documento', 'valor' => 'CODIGO', 'texto' => 'DESCRIPCION']],
                    'NRO-DOC'        => ['label' => 'Nº de documento', 'max' => 20],
                    'CUIL'           => ['label' => 'CUIL', 'max' => 20, 'listar' => true],
                    'OBRA-SOCIAL'    => ['label' => 'Obra social', 'tipo' => 'select', 'opciones' => ['tabla' => 'obra social', 'valor' => 'CODIGO', 'texto' => 'DESCRIPCION']],
                    'AFJP'           => ['label' => 'AFJP', 'tipo' => 'select', 'opciones' => ['tabla' => 'afjp', 'valor' => 'CODIGO', 'texto' => 'DESCRIPCION']],
                    'EST-CIVIL'      => ['label' => 'Estado civil', 'tipo' => 'select', 'opciones' => ['tabla' => 'estado civil', 'valor' => 'CODIGO', 'texto' => 'DESCRIPCION']],
                    'HIJOS'          => ['label' => 'Cantidad de hijos', 'tipo' => 'entero', 'defecto' => 0],
                    'TALLE-CAMISA'   => ['label' => 'Talle camisa', 'max' => 50],
                    'TALLE-PANTALON' => ['label' => 'Talle pantalón', 'max' => 50],
                    'TALLE-ZAPATO'   => ['label' => 'Talle zapato', 'max' => 50],
                    'FEC-INGRESO'    => ['label' => 'Fecha de ingreso', 'tipo' => 'fecha', 'listar' => true],
                    'BAJA'           => ['label' => 'Dado de baja', 'tipo' => 'check', 'listar' => true],
                    'FEC-EGRESO'     => ['label' => 'Fecha de egreso', 'tipo' => 'fecha'],
                    'MOTIVO-BAJA'    => ['label' => 'Motivo de la baja', 'max' => 50],
                ],
                // ValidoDatos(): con baja hace falta la fecha de egreso (posterior al ingreso); sin baja se limpian egreso y motivo
                'validar' => function (array $d) {
                    if ($d['BAJA'] !== 'S') return [];
                    if (! $d['FEC-EGRESO']) return ['c_FEC_EGRESO' => 'Para dar de baja falta la fecha de egreso.'];
                    if ($d['FEC-INGRESO'] && $d['FEC-EGRESO'] < $d['FEC-INGRESO']) return ['c_FEC_EGRESO' => 'La fecha de egreso no puede ser anterior al ingreso.'];
                    return [];
                },
                'calculados' => [
                    'FEC-EGRESO'  => fn ($d) => $d['BAJA'] === 'S' ? $d['FEC-EGRESO'] : null,
                    'MOTIVO-BAJA' => fn ($d) => $d['BAJA'] === 'S' ? $d['MOTIVO-BAJA'] : null,
                ],
                'detalle' => ['tabla' => 'hijos', 'fk' => 'EMPLEADO', 'titulo' => 'Hijos', 'orden' => 'HFEC-NAC',
                    'campos' => ['HNOMBRE' => ['label' => 'Nombre', 'max' => 50, 'requerido' => true], 'HFEC-NAC' => ['label' => 'Fecha de nacimiento', 'tipo' => 'fecha']]],
                'referencias' => ['asistencias' => 'EMPLEADO', 'obras_detalle_mo' => 'IdEmpleado', 'cargas' => 'EMPLEADO'],
            ],

            // ---------------- Proveedores ----------------
            'prv-proveedores' => [
                'tabla' => 'proveedores', 'pk' => 'CODIGO', 'titulo' => 'Proveedores', 'singular' => 'proveedor', 'vb' => 'Proveed.frm',
                'orden' => 'RAZON-SOCIAL', 'buscar' => ['RAZON-SOCIAL', 'CUIT', 'CONTACTO'],
                'campos' => $razonSocial + [
                    'Mov_int' => ['label' => 'Movimiento interno (empresa del grupo)', 'tipo' => 'check'],
                ],
                'referencias' => ['facturas prv' => 'PROVEEDOR', 'cta cte prv' => 'PROVEEDOR', 'remitos prv' => 'PROVEEDOR', 'movimientos' => 'PROVEEDOR', 'oc' => 'IdProveedor'],
            ],
        ];
    }

    public static function get(string $codigo): array
    {
        $def = self::todas()[$codigo] ?? abort(404);
        $def['codigo'] = $codigo;
        $def['url'] ??= self::url($codigo);
        $def['pk_manual'] ??= false;
        $fem = in_array(strtok($def['singular'], ' '), ['sucursal', 'cuenta', 'cartera', 'forma', 'condición', 'obra', 'ciudad', 'provincia', 'AFJP', 'materia'], true);
        $def['txt'] = $fem
            ? ['nuevo' => 'Nueva', 'creado' => 'creada', 'actualizado' => 'actualizada', 'eliminado' => 'eliminada']
            : ['nuevo' => 'Nuevo', 'creado' => 'creado', 'actualizado' => 'actualizado', 'eliminado' => 'eliminado'];
        foreach ($def['campos'] as $col => $c) {
            $def['campos'][$col] = $c + ['tipo' => 'texto', 'requerido' => false, 'unico' => false, 'mayus' => false, 'listar' => false, 'max' => null];
        }

        return $def;
    }

    /** tab-ciudades → tablas/ciudades, prv-proveedores → proveedores/proveedores ... */
    public static function url(string $codigo): string
    {
        $prefijos = ['tab' => 'tablas', 'pro' => 'produccion', 'mat' => 'materiales', 'prv' => 'proveedores'];
        [$p, $resto] = explode('-', $codigo, 2);

        return ($prefijos[$p] ?? $p) . '/' . $resto;
    }
}
