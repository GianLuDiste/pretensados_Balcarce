<?php

namespace App\Http\Controllers\Pedidos;

use App\Http\Controllers\Controller;
use App\Services\Remitos;
use Illuminate\Http\Request;
use Illuminate\Support\Facades\DB;
use Illuminate\Validation\Rule;

/**
 * Remitos de venta (remitos.frm), su consulta (BusqRem.frm), el cambio de estado facturable / no facturable (RemEdit.frm),
 * las devoluciones (Devolucion.frm) y la impresión con número de remito (ImpYaR.frm, CONTADOR REM IMP).
 * ESTADO: P = pendiente de facturar, F = facturado. NO-FACTURAR: F = se factura, V = no se factura.
 */
class RemitoController extends Controller
{
    private const FILTROS = 'filtros.ped-remitos';

    public function index(Request $r)
    {
        $r->session()->put(self::FILTROS, $r->query());

        return view('pedidos.remitos_index', $this->listado($r) + ['modo' => 'remitos']);
    }

    public function consulta(Request $r)
    {
        return view('pedidos.remitos_index', $this->listado($r) + ['modo' => 'consulta']);
    }

    /** Remitos – Cambio de estado: marcar si el remito se factura o no. */
    public function estados(Request $r)
    {
        return view('pedidos.remitos_index', $this->listado($r) + ['modo' => 'estado']);
    }

    public function cambiarEstado(Request $r, int $nro)
    {
        $d = $r->validate(['no_facturar' => ['required', Rule::in(['F', 'V'])]]);
        $this->buscar($nro);
        DB::table('remitos')->where('NRO-INT', $nro)->update(['NO-FACTURAR' => $d['no_facturar']]);

        return back()->with('ok', "Remito {$nro}: " . ($d['no_facturar'] === 'V' ? 'marcado como NO facturable.' : 'marcado como facturable.'));
    }

    public function show(int $nro)
    {
        return view('pedidos.remito_show', ['rem' => $this->buscar($nro), 'items' => $this->items($nro)]);
    }

    public function create(Request $r)
    {
        $cliente = $r->validate(['cliente' => ['nullable', 'integer', Rule::exists('clientes', 'CODIGO')]])['cliente'] ?? null;

        return view('pedidos.remito_form', $this->datosVista(null, $cliente, collect()));
    }

    public function store(Request $r)
    {
        [$cab, $items] = $this->validar($r, null);
        DB::table('contador remitos')->increment('ULTIMO');
        $nro = (int) DB::table('contador remitos')->value('ULTIMO');
        DB::table('remitos')->insert(['NRO-INT' => $nro, 'ESTADO' => 'P'] + $cab);
        Remitos::aplicar($nro, $items, $cab['FECHA']);

        return redirect()->route('ped-remitos.edit', $nro)->with('ok', "Remito Nº interno {$nro} grabado. Imprimilo para asignarle el número.");
    }

    public function edit(int $nro)
    {
        $rem = $this->buscar($nro);

        return view('pedidos.remito_form', $this->datosVista($rem, (int) $rem->CLIENTE, $this->items($nro)));
    }

    public function update(Request $r, int $nro)
    {
        $rem = $this->buscar($nro);
        if ($rem->ESTADO === 'F') return back()->withErrors(['rem' => 'El remito ya fue facturado. No puede modificarse.']);
        [$cab, $items] = $this->validar($r, $nro);
        Remitos::revertir($nro);
        DB::table('remitos')->where('NRO-INT', $nro)->update($cab);
        Remitos::aplicar($nro, $items, $cab['FECHA']);

        return redirect()->route('ped-remitos.edit', $nro)->with('ok', "Remito Nº interno {$nro} actualizado.");
    }

    /** Command3D3_Click + Verificar(): no se borra un remito facturado. */
    public function destroy(int $nro)
    {
        $rem = $this->buscar($nro);
        if ($rem->ESTADO === 'F') return back()->withErrors(['rem' => 'El remito ya fue facturado. No puede borrarse.']);
        Remitos::revertir($nro);
        DB::table('remitos')->where('NRO-INT', $nro)->delete();

        return redirect(route('ped-remitos.index', session(self::FILTROS, [])))->with('ok', "Remito Nº interno {$nro} eliminado; se devolvió el stock y lo entregado de las OC.");
    }

    /** ImpYaR.frm: la primera impresión le asigna el número de remito (CONTADOR REM IMP). */
    public function imprimir(Request $r, int $nro)
    {
        $rem = $this->buscar($nro);
        if (! $rem->NUMERO && auth()->user()->puedeModificar('ped-remitos')) {
            DB::table('contador rem imp')->increment('ULTIMO');
            DB::table('remitos')->where('NRO-INT', $nro)->update(['NUMERO' => (int) DB::table('contador rem imp')->value('ULTIMO')]);
            $rem = $this->buscar($nro);
        }

        return view('pedidos.remito_print', ['rem' => $rem, 'items' => $this->items($nro), 'copias' => max(1, min(4, (int) $r->query('copias', 1)))]);
    }

    // ------------------------------------------------------------------ Devoluciones (Devolucion.frm)

    public function devolucion(Request $r)
    {
        $nro = $r->validate(['remito' => ['nullable', 'integer']])['remito'] ?? null;
        $rem = $nro ? DB::table('remitos as r')->leftJoin('clientes as c', 'c.CODIGO', '=', 'r.CLIENTE')->where(fn ($q) => $q->where('r.NRO-INT', $nro)->orWhere('r.NUMERO', $nro))
            ->first(['r.*', 'c.RAZON-SOCIAL as CLIENTE_NOMBRE']) : null;

        return view('pedidos.devolucion', ['rem' => $rem, 'buscado' => $nro, 'items' => $rem ? $this->items($rem->{'NRO-INT'})->where('ARTICULO', '>', 0) : collect()]);
    }

    public function grabarDevolucion(Request $r)
    {
        $d = $r->validate(['remito' => ['required', 'integer'], 'fecha' => ['required', 'date'], 'dev' => ['required', 'array'], 'dev.*' => ['nullable', 'numeric', 'min:0']]);
        $rem = $this->buscar((int) $d['remito']);
        $nro = $rem->{'NRO-INT'};
        $items = DB::table('remitos items')->where('NRO-REM', $nro)->get()->keyBy(fn ($i) => $i->ARTICULO . '-' . $i->IdItem_OC);
        $n = 0;
        $ocs = [];
        foreach ($d['dev'] as $clave => $cant) {
            $cant = (float) $cant;
            $it = $items[$clave] ?? null;
            if (! $it || $cant <= 0) continue;
            if ($cant > (float) $it->CANTIDAD) {
                return back()->withErrors(['dev' => "No se puede devolver más de lo entregado ({$it->CANTIDAD})."])->withInput();
            }
            DB::table('remitos items')->where('NRO-REM', $nro)->where('ARTICULO', $it->ARTICULO)->where('IdItem_OC', $it->IdItem_OC)
                ->update(['Cant_devuelta' => (float) $it->Cant_devuelta + $cant, 'Fec_devolucion' => $d['fecha'], 'CANTIDAD' => (float) $it->CANTIDAD - $cant,
                    'IMP-TOTAL' => round(((float) $it->CANTIDAD - $cant) * (float) $it->{'IMP-UNIT'}, 2)]);
            if ($it->IdItem_OC && ($v = DB::table('oc vtos')->where('ID', $it->IdItem_OC)->first())) {
                DB::table('oc vtos')->where('ID', $v->ID)->update(['CANT-ENT' => max(0, (int) $v->{'CANT-ENT'} - (int) $cant),
                    'Cant_devuelta' => (float) $v->Cant_devuelta + $cant, 'Fec_devolucion' => $d['fecha']]);
                $ocs[$v->{'NRO-OC'}] = true;
            }
            \App\Services\Stock::moverArticulo((int) $it->ARTICULO, $cant, $d['fecha'], 'D', ['remito' => $nro, 'lote' => 0]);
            $n++;
        }
        DB::table('remitos')->where('NRO-INT', $nro)->update(['IMP-TOTAL' => DB::table('remitos items')->where('NRO-REM', $nro)->sum('IMP-TOTAL')]);
        foreach (array_keys($ocs) as $oc) OrdenCompraController::totalizar((int) $oc);

        return redirect()->route('ped-devoluciones.index', ['remito' => $nro])->with('ok', $n ? "Devolución registrada ({$n} artículo(s)); volvieron al stock." : 'No se cargó ninguna cantidad a devolver.');
    }

    // ------------------------------------------------------------------

    private function listado(Request $r): array
    {
        $f = $r->validate(['nro' => ['nullable', 'integer'], 'cliente' => ['nullable', 'integer'], 'desde' => ['nullable', 'date'], 'hasta' => ['nullable', 'date'],
            'estado' => ['nullable', Rule::in(['P', 'F', 'NF'])]]);
        $remitos = DB::table('remitos as r')->leftJoin('clientes as c', 'c.CODIGO', '=', 'r.CLIENTE')
            ->when($f['nro'] ?? null, fn ($q, $v) => $q->where(fn ($w) => $w->where('r.NUMERO', $v)->orWhere('r.NRO-INT', $v)))
            ->when($f['cliente'] ?? null, fn ($q, $v) => $q->where('r.CLIENTE', $v))
            ->when($f['desde'] ?? null, fn ($q, $v) => $q->whereDate('r.FECHA', '>=', $v))
            ->when($f['hasta'] ?? null, fn ($q, $v) => $q->whereDate('r.FECHA', '<=', $v))
            ->when(($f['estado'] ?? null) === 'P', fn ($q) => $q->where('r.ESTADO', 'P')->where('r.NO-FACTURAR', '!=', 'V'))
            ->when(($f['estado'] ?? null) === 'F', fn ($q) => $q->where('r.ESTADO', 'F'))
            ->when(($f['estado'] ?? null) === 'NF', fn ($q) => $q->where('r.NO-FACTURAR', 'V'))
            ->orderByDesc('r.NRO-INT')->select('r.*', 'c.RAZON-SOCIAL as CLIENTE_NOMBRE')
            ->paginate(25)->withQueryString();

        return ['remitos' => $remitos, 'clientes' => DB::table('clientes')->orderBy('RAZON-SOCIAL')->pluck('RAZON-SOCIAL', 'CODIGO')];
    }

    /** @return array{0: array, 1: array} cabecera y renglones normalizados */
    private function validar(Request $r, ?int $nro): array
    {
        $d = $r->validate([
            'cliente' => ['required', 'integer', Rule::exists('clientes', 'CODIGO')],
            'fecha' => ['required', 'date'],
            'bultos' => ['nullable', 'integer', 'min:0'],
            'transportista' => ['nullable', 'integer', Rule::exists('transportistas', 'CODIGO')],
            'chofer' => ['nullable', 'string', 'max:50'], 'patente' => ['nullable', 'string', 'max:50'], 'acoplado' => ['nullable', 'string', 'max:50'],
            'no_facturar' => ['nullable', 'boolean'],
            'items' => ['required', 'array'],
            'items.*.tipo' => ['required', Rule::in(['A', 'M', 'H'])],
            'items.*.codigo' => ['required', 'integer'],
            'items.*.cantidad' => ['nullable', 'numeric', 'min:0'],
            'items.*.precio' => ['nullable', 'numeric', 'min:0'],
            'items.*.id_oc' => ['nullable', 'integer'],
            'items.*.nro_oc' => ['nullable', 'integer'],
        ], [], ['items.*.cantidad' => 'cantidad', 'items.*.precio' => 'precio']);

        $items = [];
        $actuales = $nro ? DB::table('remitos items')->where('NRO-REM', $nro)->whereNotNull('IdItem_OC')->pluck('CANTIDAD', 'IdItem_OC') : collect();
        foreach ($d['items'] as $it) {
            $cant = (float) ($it['cantidad'] ?? 0);
            if ($cant <= 0) continue;
            if (! empty($it['id_oc'])) {   // no entregar más de lo pendiente (+ lo que ya tenía este remito)
                $v = DB::table('oc vtos')->where('ID', $it['id_oc'])->first();
                $max = $v ? (float) $v->CANTIDAD - (float) $v->{'CANT-ENT'} + (float) ($actuales[$it['id_oc']] ?? 0) : 0;
                if ($cant > $max) {
                    throw \Illuminate\Validation\ValidationException::withMessages(['items' => "Se intenta entregar {$cant} de un renglón de OC con {$max} pendientes."]);
                }
            }
            $items[] = ['tipo' => $it['tipo'], 'codigo' => (int) $it['codigo'], 'cantidad' => $cant, 'precio' => (float) ($it['precio'] ?? 0),
                'id_oc' => ! empty($it['id_oc']) ? (int) $it['id_oc'] : null, 'nro_oc' => ! empty($it['nro_oc']) ? (int) $it['nro_oc'] : 0];
        }
        if (! $items) throw \Illuminate\Validation\ValidationException::withMessages(['items' => 'No hay artículos seleccionados (cargá alguna cantidad a entregar).']);

        return [[
            'FECHA' => $d['fecha'], 'CLIENTE' => $d['cliente'], 'BULTOS' => $d['bultos'] ?? 0, 'TRANSPORTISTA' => $d['transportista'] ?? null,
            'CHOFER' => $d['chofer'] ?? null, 'PATENTE' => $d['patente'] ?? null, 'PATENTE_ACOPLADO' => $d['acoplado'] ?? null,
            'NO-FACTURAR' => ! empty($d['no_facturar']) ? 'V' : 'F',
            'IMP-TOTAL' => round(collect($items)->sum(fn ($i) => $i['cantidad'] * $i['precio']), 2),
        ], $items];
    }

    private function buscar(int $nro): object
    {
        return DB::table('remitos as r')->leftJoin('clientes as c', 'c.CODIGO', '=', 'r.CLIENTE')
            ->leftJoin('ciudades as ci', 'ci.CODIGO', '=', 'c.LOCALIDAD')
            ->leftJoin('transportistas as t', 't.CODIGO', '=', 'r.TRANSPORTISTA')
            ->leftJoin('ciudades as ct', 'ct.CODIGO', '=', 't.LOCALIDAD')
            ->where('r.NRO-INT', $nro)
            ->first(['r.*', 'c.RAZON-SOCIAL as CLIENTE_NOMBRE', 'c.DIRECCION as CLI_DIRECCION', 'c.CUIT as CLI_CUIT', 'c.COD-POSTAL as CLI_CP', 'ci.DESCRIPCION as CLI_CIUDAD',
                't.RAZON-SOCIAL as TRANSP', 't.DIRECCION as TRANSP_DIR', 't.CUIT as TRANSP_CUIT', 'ct.DESCRIPCION as TRANSP_CIUDAD']) ?? abort(404);
    }

    /** "Items del Remito". */
    private function items(int $nro)
    {
        return DB::table('remitos items as i')->leftJoin('articulos as a', 'a.CODIGO', '=', 'i.ARTICULO')
            ->leftJoin('materiales as m', 'm.CODIGO', '=', 'i.Material')
            ->leftJoin('ordenes compra as o', 'o.NRO-INT', '=', 'i.NRO-OC')
            ->where('i.NRO-REM', $nro)
            ->get(['i.*', 'a.IDENTIFICACION', 'a.DESCRIPCION as ART_DESC', 'm.DESCRIPCION as MAT_DESC', 'o.NUMERO as OC_NUMERO']);
    }

    private function datosVista(?object $rem, ?int $cliente, $items): array
    {
        return [
            'rem' => $rem, 'cliente' => $cliente, 'items' => $items,
            'pendientes' => $cliente ? Remitos::pendientes($cliente) : collect(),
            'clientes' => DB::table('clientes')->orderBy('RAZON-SOCIAL')->pluck('RAZON-SOCIAL', 'CODIGO'),
            'transportistas' => DB::table('transportistas')->orderBy('RAZON-SOCIAL')->pluck('RAZON-SOCIAL', 'CODIGO'),
            'articulos' => DB::table('articulos')->orderBy('IDENTIFICACION')->get(['CODIGO', 'IDENTIFICACION', 'DESCRIPCION', 'COSTO', 'Prod_Elaborado']),
            'materiales' => DB::table('materiales')->orderBy('DESCRIPCION')->get(['CODIGO', 'DESCRIPCION', 'Pcio_Costo']),
            'volver' => route('ped-remitos.index', session(self::FILTROS, [])),
        ];
    }
}
