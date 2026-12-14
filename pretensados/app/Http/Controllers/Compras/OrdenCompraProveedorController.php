<?php

namespace App\Http\Controllers\Compras;

use App\Http\Controllers\Controller;
use App\Support\EstadoOc;
use App\Support\NumeroALetras;
use Illuminate\Http\Request;
use Illuminate\Support\Facades\DB;
use Illuminate\Validation\Rule;

/**
 * Sistema Compras: órdenes de compra a proveedores (Compras\frmOC.frm y Compras\BusqOC.frm, unificadas en una sola pantalla:
 * con nivel M se modifican, con nivel C solo se consultan).
 *   OC        cabecera (IdOC por CONTADOR_OC.UltimaOC; NroCbte = número impreso), fechas de emisión, vigencia,
 *             aprobación, recepción y cierre, condición de compra, forma de pago, quién confeccionó / retiró / autorizó
 *   OC_ITEMS  renglones: materia prima del maestro (IdMaterial; Observaciones = su descripción), unidad, cantidad, precio,
 *             % IVA y fecha de recepción. Las OC anteriores tienen solo la descripción libre.
 * Estado (EstadoOc): Pendiente → Recibida Parcial / Total según los Ingresos de materia prima generados desde la OC;
 * Anulada solo desde Pendiente sin ingresos (y se puede reactivar). Con ingresos, o no pendiente, no se modifica.
 * La impresión (reporte OC.RPT) lleva el total en letras.
 */
class OrdenCompraProveedorController extends Controller
{
    private const CBTE = ['IdEmpresa' => 1, 'IdSucursal' => 1, 'TipoCbte' => 'OC', 'GrupoCbte' => 2000, 'LetraCbte' => 'O'];
    private const FILTROS = 'filtros.cmp-oc';

    public function index(Request $r)
    {
        self::ordenarRango($r);
        $r->session()->put(self::FILTROS, $r->query());

        return view('compras.oc_index', $this->listado($r));
    }

    /** Si "Hasta" es anterior a "Desde" se intercambian, y el filtro muestra y busca el rango ya acomodado. */
    public static function ordenarRango(Request $r): void
    {
        $desde = $r->query('desde');
        $hasta = $r->query('hasta');
        if (is_string($desde) && is_string($hasta) && strtotime($desde) && strtotime($hasta) && strtotime($hasta) < strtotime($desde)) {
            $r->query->set('desde', $hasta);
            $r->query->set('hasta', $desde);
        }
    }

    public function create()
    {
        $hoy = now()->toDateString();
        // Sin Nº de OC: no se propone uno que otra persona podría usar antes; se asigna recién al grabar (store).
        $oc = (object) ['IdOC' => null, 'NroCbte' => null, 'Fecha' => $hoy, 'Fecha_Vigencia' => $hoy,
            'Fecha_Aprobacion' => $hoy, 'Fecha_Recepcion' => $hoy, 'Fecha_Cierre' => $hoy, 'IdStatus' => EstadoOc::PENDIENTE, 'IdProveedor' => null, 'IdCondCpra' => null,
            'FormaPago' => null, 'LugarEntrega' => null, 'Comentarios' => null, 'Confecciono' => auth()->user()->name, 'Retiro' => null, 'Autorizo' => null];

        return view('compras.oc_form', $this->datosVista($oc, collect()));
    }

    public function store(Request $r)
    {
        $d = $this->validar($r);

        // El Nº de OC no se carga: es correlativo y se asigna al grabar. Bloquear el contador serializa las altas,
        // así dos personas que abrieron «Nueva OC» a la vez no graban el mismo número.
        $id = DB::transaction(function () use (&$d) {
            DB::table('contador_oc')->lockForUpdate()->first();
            $d['nro'] = (int) DB::table('oc')->max('NroCbte') + 1;
            DB::table('contador_oc')->increment('UltimaOC');
            $id = (int) DB::table('contador_oc')->value('UltimaOC');
            DB::table('oc')->insert(['IdOC' => $id] + self::CBTE + $this->cabecera($d) + ['IdStatus' => 1]);
            $this->grabarItems($id, $d);

            return $id;
        });

        return redirect()->route('cmp-oc.edit', $id)->with('ok', "Orden de compra Nº {$d['nro']} grabada.");
    }

    public function edit(int $id)
    {
        $oc = $this->buscar($id);

        return view('compras.oc_form', $this->datosVista($oc, $this->items($id)) + [
            'ingresos'      => EstadoOc::ingresos($id),
            'noModificable' => $this->motivoNoModificable($oc),
            'noEliminable'  => $this->motivoNoEliminable($oc),
        ]);
    }

    public function update(Request $r, int $id)
    {
        $oc = $this->buscar($id);
        if ($msg = $this->motivoNoModificable($oc)) {
            return redirect()->route('cmp-oc.edit', $id)->withErrors(['oc' => $msg]);
        }
        $d = $this->validar($r) + ['nro' => (int) $oc->NroCbte];
        DB::table('oc')->where('IdOC', $id)->update($this->cabecera($d));
        $this->grabarItems($id, $d);

        return redirect()->route('cmp-oc.edit', $id)->with('ok', "Orden de compra Nº {$d['nro']} actualizada.");
    }

    public function destroy(int $id)
    {
        $oc = $this->buscar($id);
        if ($msg = $this->motivoNoEliminable($oc)) {
            return redirect()->route('cmp-oc.edit', $id)->withErrors(['oc' => $msg]);
        }
        DB::table('oc_items')->where('IdOC', $id)->delete();
        DB::table('oc')->where('IdOC', $id)->delete();

        return redirect(route('cmp-oc.index', session(self::FILTROS, [])))->with('ok', "Orden de compra Nº {$oc->NroCbte} eliminada.");
    }

    /** Anular: solo una OC pendiente y sin ingresos de materia prima. */
    public function anular(int $id)
    {
        $oc = $this->buscar($id);
        if ((int) ($oc->IdStatus ?? EstadoOc::PENDIENTE) !== EstadoOc::PENDIENTE || EstadoOc::ingresos($id)->isNotEmpty()) {
            return redirect()->route('cmp-oc.edit', $id)
                ->withErrors(['oc' => "La OC Nº {$oc->NroCbte} está " . EstadoOc::nombre($oc->IdStatus) . ': solo se anula una OC pendiente y sin ingresos.']);
        }
        DB::table('oc')->where('IdOC', $id)->update(['IdStatus' => EstadoOc::ANULADA]);

        return redirect()->route('cmp-oc.edit', $id)->with('ok', "Orden de compra Nº {$oc->NroCbte} anulada.");
    }

    /** Reactivar una OC anulada: vuelve a Pendiente. */
    public function reactivar(int $id)
    {
        $oc = $this->buscar($id);
        if ((int) $oc->IdStatus !== EstadoOc::ANULADA || $oc->IdStatus === null) {
            return redirect()->route('cmp-oc.edit', $id)->withErrors(['oc' => "La OC Nº {$oc->NroCbte} no está anulada."]);
        }
        DB::table('oc')->where('IdOC', $id)->update(['IdStatus' => EstadoOc::PENDIENTE]);

        return redirect()->route('cmp-oc.edit', $id)->with('ok', "Orden de compra Nº {$oc->NroCbte} reactivada: quedó Pendiente.");
    }

    /** Solo se modifica una OC pendiente y sin ingresos. */
    private function motivoNoModificable(object $oc): ?string
    {
        if ($ingresos = $this->textoIngresos($oc)) {
            return "La OC Nº {$oc->NroCbte} tiene {$ingresos}: no se puede modificar.";
        }
        $estado = $oc->IdStatus === null ? EstadoOc::PENDIENTE : (int) $oc->IdStatus;
        if ($estado === EstadoOc::ANULADA) {
            return "La OC Nº {$oc->NroCbte} está Anulada: para modificarla, primero reactivala.";
        }
        if ($estado !== EstadoOc::PENDIENTE) {
            return "La OC Nº {$oc->NroCbte} está " . EstadoOc::nombre($estado) . ': no se puede modificar.';
        }

        return null;
    }

    /** No se elimina una OC con ingresos de materia prima. */
    private function motivoNoEliminable(object $oc): ?string
    {
        $ingresos = $this->textoIngresos($oc);

        return $ingresos ? "La OC Nº {$oc->NroCbte} tiene {$ingresos}: no se puede eliminar." : null;
    }

    /** "el ingreso de materia prima Nº interno 7" / "los ingresos … 7, 9", o null si no tiene. */
    private function textoIngresos(object $oc): ?string
    {
        $nros = EstadoOc::ingresos($oc->IdOC)->pluck('NRO-INT');
        if ($nros->isEmpty()) {
            return null;
        }

        return ($nros->count() === 1 ? 'el ingreso de materia prima Nº interno ' : 'los ingresos de materia prima Nº interno ') . $nros->implode(', ');
    }

    /** cmdImp_Click (reporte OC.RPT). */
    public function imprimir(int $id)
    {
        $oc = $this->buscar($id);

        return view('compras.oc_print', ['oc' => $oc, 'items' => $this->items($id), 'letras' => NumeroALetras::pesos((float) $oc->Total_Neto)]);
    }

    // ------------------------------------------------------------------

    private function listado(Request $r): array
    {
        $f = $r->validate(['nro' => ['nullable', 'integer'], 'proveedor' => ['nullable', 'integer'], 'desde' => ['nullable', 'date'], 'hasta' => ['nullable', 'date'],
            'texto' => ['nullable', 'string', 'max:50'], 'estado' => ['nullable', 'integer', Rule::in(array_keys(EstadoOc::NOMBRES))]]);
        $estado = isset($f['estado']) ? (int) $f['estado'] : null;
        $ocs = DB::table('oc as o')->leftJoin('proveedores as p', 'p.CODIGO', '=', 'o.IdProveedor')
            ->when($f['nro'] ?? null, fn ($q, $v) => $q->where('o.NroCbte', $v))
            ->when($f['proveedor'] ?? null, fn ($q, $v) => $q->where('o.IdProveedor', $v))
            ->when($f['desde'] ?? null, fn ($q, $v) => $q->whereDate('o.Fecha', '>=', $v))
            ->when($f['hasta'] ?? null, fn ($q, $v) => $q->whereDate('o.Fecha', '<=', $v))
            ->when($estado !== null, fn ($q) => $estado === EstadoOc::PENDIENTE
                ? $q->where(fn ($w) => $w->whereNull('o.IdStatus')->orWhere('o.IdStatus', $estado))
                : $q->where('o.IdStatus', $estado))
            ->when($f['texto'] ?? null, fn ($q, $v) => $q->whereExists(fn ($e) => $e->from('oc_items as i')->whereColumn('i.IdOC', 'o.IdOC')->where('i.Observaciones', 'like', "%{$v}%")))
            ->orderByDesc('o.IdOC')
            ->select('o.*', 'p.RAZON-SOCIAL as PROVEEDOR')
            ->paginate(25)->withQueryString();

        // Detalle de cada OC de la página: "cantidad unidad descripción" de sus renglones, separados por " · ".
        $renglones = DB::table('oc_items')->whereIn('IdOC', $ocs->pluck('IdOC'))->orderBy('IdOC')->orderBy('Nro_Renglon')->get()->groupBy('IdOC');
        $ocs->getCollection()->each(fn ($o) => $o->DETALLE = ($renglones[$o->IdOC] ?? collect())
            ->map(fn ($i) => implode(' ', array_filter([0 + $i->Cantidad, $i->IdUnidad, $i->Observaciones], fn ($v) => $v !== null && $v !== '')))->implode(' · '));

        return ['ocs' => $ocs, 'proveedores' => DB::table('proveedores')->orderBy('RAZON-SOCIAL')->pluck('RAZON-SOCIAL', 'CODIGO')];
    }

    private function validar(Request $r): array
    {
        return $r->validate([
            'proveedor'        => ['required', 'integer', Rule::exists('proveedores', 'CODIGO')],
            'fecha'            => ['required', 'date'],
            'fecha_vigencia'   => ['required', 'date', 'after_or_equal:fecha'],
            'fecha_aprobacion' => ['required', 'date', 'after_or_equal:fecha'],
            'fecha_recepcion'  => ['required', 'date', 'after_or_equal:fecha'],
            'fecha_cierre'     => ['required', 'date', 'after_or_equal:fecha'],
            'cond_compra'      => ['required', 'integer', Rule::exists('formas de pago', 'CODIGO')],
            'forma_pago'       => ['nullable', 'string', 'max:56'],
            'lugar_entrega'    => ['nullable', 'string', 'max:80'],
            'comentarios'      => ['nullable', 'string', 'max:2000'],
            'confecciono'      => ['nullable', 'string', 'max:50'],
            'retiro'           => ['nullable', 'string', 'max:50'],
            'autorizo'         => ['nullable', 'string', 'max:50'],
            'items'            => ['required', 'array', 'min:1'],
            'items.*.material' => ['required', 'integer', Rule::exists('materiales', 'CODIGO')],
            'items.*.unidad'   => ['nullable', Rule::exists('unidades', 'IdUnidad')],
            'items.*.cantidad' => ['required', 'numeric', 'gt:0'],
            'items.*.precio'   => ['required', 'numeric', 'gt:0'],
            'items.*.iva'      => ['nullable', 'numeric', 'min:0', 'max:100'],
            'items.*.recepcion'=> ['nullable', 'date', 'after_or_equal:fecha'],
        ], [
            'items.required'                => 'Cargá al menos un renglón.',
            'items.*.material.required'     => 'Renglón :position: elegí la materia prima.',
            'after_or_equal'                => 'La fecha de :attribute no puede ser anterior a la fecha de emisión.',
            'items.*.recepcion.after_or_equal' => 'Renglón :position: la fecha de recepción no puede ser anterior a la fecha de emisión.',
            'items.*.cantidad.gt'           => 'Renglón :position: la cantidad debe ser mayor que 0.',
            'items.*.precio.required'       => 'Renglón :position: cargá el precio unitario.',
            'items.*.precio.gt'             => 'Renglón :position: el precio unitario debe ser mayor que 0.',
        ], [
            'fecha_vigencia' => 'vigencia', 'fecha_aprobacion' => 'aprobación', 'fecha_recepcion' => 'recepción', 'fecha_cierre' => 'cierre',
            'cond_compra' => 'condición de compra', 'fecha' => 'fecha de emisión',
            'items.*.material' => 'materia prima', 'items.*.cantidad' => 'cantidad', 'items.*.precio' => 'precio', 'items.*.iva' => '% IVA',
        ]);
    }

    private function cabecera(array $d): array
    {
        $t = $this->totales($d['items']);

        return ['NroCbte' => $d['nro'], 'IdProveedor' => $d['proveedor'], 'Fecha' => $d['fecha'], 'Fecha_Vigencia' => $d['fecha_vigencia'],
            'Fecha_Aprobacion' => $d['fecha_aprobacion'], 'Fecha_Recepcion' => $d['fecha_recepcion'], 'Fecha_Cierre' => $d['fecha_cierre'],
            'IdCondCpra' => $d['cond_compra'], 'FormaPago' => $d['forma_pago'] ?? null, 'LugarEntrega' => $d['lugar_entrega'] ?? null,
            'Comentarios' => $d['comentarios'] ?? null, 'Confecciono' => $d['confecciono'] ?? null, 'Retiro' => $d['retiro'] ?? null,
            'Autorizo' => $d['autorizo'] ?? null, 'Importe_Total_OC' => $t['neto'], 'Importe_Total_IVA' => $t['iva'], 'Total_Neto' => $t['total']];
    }

    private function totales(array $items): array
    {
        $neto = $iva = 0;
        foreach ($items as $i) {
            $st = (float) $i['cantidad'] * (float) ($i['precio'] ?? 0);
            $neto += $st;
            $iva += $st * (float) ($i['iva'] ?? 0) / 100;
        }

        return ['neto' => round($neto, 2), 'iva' => round($iva, 2), 'total' => round($neto + $iva, 2)];
    }

    private function grabarItems(int $id, array $d): void
    {
        $materiales = DB::table('materiales')->whereIn('CODIGO', array_column($d['items'], 'material'))->pluck('DESCRIPCION', 'CODIGO');
        $filas = [];
        foreach (array_values($d['items']) as $n => $i) {
            $pu = (float) ($i['precio'] ?? 0);
            $pIva = (float) ($i['iva'] ?? 0);
            $impIva = round((float) $i['cantidad'] * $pu * $pIva / 100, 2);
            $filas[] = self::CBTE + ['IdOC' => $id, 'NroCbte' => $d['nro'], 'Nro_Renglon' => $n + 1, 'IdMaterial' => (int) $i['material'],
                'Observaciones' => mb_substr((string) $materiales[(int) $i['material']], 0, 75),
                'IdUnidad' => $i['unidad'] ?? null, 'Cantidad' => (float) $i['cantidad'], 'Precio_Unitario' => $pu, 'Porc_IVA' => $pIva,
                'Imp_IVA' => $impIva, 'PrecioUnitario_Net' => round($pu * (1 + $pIva / 100), 4),
                'Precio_Total' => round((float) $i['cantidad'] * $pu, 2), 'Precio_Total_Neto' => round((float) $i['cantidad'] * $pu + $impIva, 2),
                'IdStatus' => 1, 'Fecha_Recepcion' => $i['recepcion'] ?? null];
        }
        DB::table('oc_items')->where('IdOC', $id)->delete();
        DB::table('oc_items')->insert($filas);
    }

    private function buscar(int $id): object
    {
        return DB::table('oc as o')->leftJoin('proveedores as p', 'p.CODIGO', '=', 'o.IdProveedor')
            ->leftJoin('formas de pago as f', 'f.CODIGO', '=', 'o.IdCondCpra')
            ->leftJoin('iva as i', 'i.CODIGO', '=', 'p.IVA')
            ->where('o.IdOC', $id)
            ->first(['o.*', 'p.RAZON-SOCIAL as PROVEEDOR', 'p.DIRECCION as PRV_DIRECCION', 'p.TELEFONO as PRV_TELEFONO', 'p.CUIT as PRV_CUIT',
                'i.DESCRIPCION as PRV_IVA', 'f.DESCRIPCION as COND_COMPRA']) ?? abort(404);
    }

    private function items(int $id)
    {
        return DB::table('oc_items')->where('IdOC', $id)->orderBy('Nro_Renglon')->get();
    }

    private function datosVista(object $oc, $items): array
    {
        return [
            'oc' => $oc, 'items' => $items,
            'proveedores' => DB::table('proveedores')->orderBy('RAZON-SOCIAL')->pluck('RAZON-SOCIAL', 'CODIGO'),
            'formas'      => DB::table('formas de pago')->orderBy('DESCRIPCION')->pluck('DESCRIPCION', 'CODIGO'),
            'unidades'    => DB::table('unidades')->orderBy('IdUnidad')->pluck('Descripcion', 'IdUnidad'),
            'materiales'  => DB::table('materiales')->orderBy('DESCRIPCION')->get(['CODIGO', 'DESCRIPCION', 'IdUnidad', 'Pcio_Costo']),
            'volver'      => route('cmp-oc.index', session(self::FILTROS, [])),
        ];
    }
}
