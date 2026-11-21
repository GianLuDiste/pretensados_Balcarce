<?php

namespace App\Http\Controllers\Materiales;

use App\Http\Controllers\Controller;
use App\Services\Stock;
use Illuminate\Http\Request;
use Illuminate\Support\Carbon;
use Illuminate\Support\Facades\DB;
use Illuminate\Validation\Rule;

/**
 * Ingreso de materia prima = remitos de proveedores (RemProv.frm).
 *   REMITOS PRV (cabecera, Nº interno por CONTADOR REMITOS PRV) + REMITOS PRV ITEMS
 *   Cada material entra al stock (STOCK_MP) con un movimiento tipo R (STOCK_MP_MOV.REMITO = Nº interno).
 *   Al modificar se ajusta el stock por la diferencia; al borrar se descuenta lo ingresado (sin bajar de 0, como el VB).
 * El listado con filtros e impresión es el "informe" pedido en el relevamiento.
 */
class IngresoMateriaPrimaController extends Controller
{
    private const FILTROS = 'filtros.mat-ingreso';

    public function index(Request $r)
    {
        $r->session()->put(self::FILTROS, $r->query());

        return view('materiales.ingresos_index', [
            'remitos'     => $this->consulta($r)->paginate(25)->withQueryString(),
            'proveedores' => DB::table('proveedores')->orderBy('RAZON-SOCIAL')->pluck('RAZON-SOCIAL', 'CODIGO'),
        ]);
    }

    /** Informe de ingresos: remitos con su detalle de materiales, para el filtro actual. */
    public function imprimir(Request $r)
    {
        $remitos = $this->consulta($r)->get();
        $items = DB::table('remitos prv items as i')->leftJoin('materiales as m', 'm.CODIGO', '=', 'i.MATERIAL')
            ->whereIn('i.NRO-REM', $remitos->pluck('NRO-INT'))->get(['i.*', 'm.DESCRIPCION'])->groupBy('NRO-REM');

        return view('materiales.ingresos_print', ['remitos' => $remitos, 'items' => $items, 'filtro' => $this->textoFiltro($r)]);
    }

    public function create()
    {
        return view('materiales.ingresos_form', $this->datosVista(null, collect()));
    }

    public function store(Request $r)
    {
        $d = $this->validar($r);
        DB::table('contador remitos prv')->increment('ULTIMO');
        $nro = (int) DB::table('contador remitos prv')->value('ULTIMO');
        DB::table('remitos prv')->insert(['NRO-INT' => $nro] + $this->cabecera($d));
        $this->grabarItems($nro, $d, collect());

        return redirect()->route('mat-ingreso.edit', $nro)->with('ok', "Remito de proveedor Nº interno {$nro} grabado. Se actualizó el stock de materias primas.");
    }

    public function edit(int $nro)
    {
        $rem = $this->buscar($nro);

        return view('materiales.ingresos_form', $this->datosVista($rem, $this->items($nro)));
    }

    public function update(Request $r, int $nro)
    {
        $this->buscar($nro);
        $d = $this->validar($r);
        $anteriores = $this->items($nro);
        DB::table('remitos prv')->where('NRO-INT', $nro)->update($this->cabecera($d));
        $this->grabarItems($nro, $d, $anteriores);

        return redirect()->route('mat-ingreso.edit', $nro)->with('ok', "Remito Nº interno {$nro} actualizado. Se ajustó el stock por las diferencias.");
    }

    /** Command3D3_Click del VB: descuenta del stock lo ingresado y borra remito, ítems y movimientos. */
    public function destroy(int $nro)
    {
        $rem = $this->buscar($nro);
        foreach ($this->items($nro) as $it) {
            Stock::moverMaterial((int) $it->MATERIAL, $it->IdUnidad, -(float) $it->CANTIDAD, (string) $rem->FECHA, 'R', ['sin_negativo' => true, 'sin_movimiento' => true]);
        }
        DB::table('remitos prv items')->where('NRO-REM', $nro)->delete();
        DB::table('stock_mp_mov')->where('REMITO', $nro)->where('TIPO_MOV', 'R')->delete();
        DB::table('remitos prv')->where('NRO-INT', $nro)->delete();

        return redirect(route('mat-ingreso.index', session(self::FILTROS, [])))->with('ok', "Remito Nº interno {$nro} eliminado y descontado del stock.");
    }

    // ------------------------------------------------------------------

    private function consulta(Request $r)
    {
        $f = $r->validate(['desde' => ['nullable', 'date'], 'hasta' => ['nullable', 'date'], 'proveedor' => ['nullable', 'integer'], 'numero' => ['nullable', 'integer']]);

        return DB::table('remitos prv as r')->leftJoin('proveedores as p', 'p.CODIGO', '=', 'r.PROVEEDOR')
            ->when($f['desde'] ?? null, fn ($q, $v) => $q->whereDate('r.FECHA', '>=', $v))
            ->when($f['hasta'] ?? null, fn ($q, $v) => $q->whereDate('r.FECHA', '<=', $v))
            ->when($f['proveedor'] ?? null, fn ($q, $v) => $q->where('r.PROVEEDOR', $v))
            ->when($f['numero'] ?? null, fn ($q, $v) => $q->where(fn ($w) => $w->where('r.NUMERO', $v)->orWhere('r.NRO-INT', $v)))
            ->orderByDesc('r.FECHA')->orderByDesc('r.NRO-INT')
            ->select('r.*', 'p.RAZON-SOCIAL as PROVEEDOR_NOMBRE');
    }

    private function textoFiltro(Request $r): string
    {
        $p = [];
        if ($r->desde) $p[] = 'Desde ' . Carbon::parse($r->desde)->format('d/m/Y');
        if ($r->hasta) $p[] = 'Hasta ' . Carbon::parse($r->hasta)->format('d/m/Y');
        if ($r->proveedor) $p[] = 'Proveedor: ' . DB::table('proveedores')->where('CODIGO', $r->proveedor)->value('RAZON-SOCIAL');

        return implode(' · ', $p);
    }

    private function buscar(int $nro): object
    {
        return DB::table('remitos prv')->where('NRO-INT', $nro)->first() ?? abort(404);
    }

    /** "Items Remito Prv" del VB. */
    private function items(int $nro)
    {
        return DB::table('remitos prv items as i')->leftJoin('materiales as m', 'm.CODIGO', '=', 'i.MATERIAL')
            ->where('i.NRO-REM', $nro)->get(['i.*', 'm.DESCRIPCION']);
    }

    private function validar(Request $r): array
    {
        return $r->validate([
            'fecha'            => ['required', 'date'],
            'proveedor'        => ['required', 'integer', Rule::exists('proveedores', 'CODIGO')],
            'numero'           => ['nullable', 'integer', 'min:0'],
            'bultos'           => ['nullable', 'integer', 'min:0'],
            'items'            => ['required', 'array', 'min:1'],
            'items.*.material' => ['required', 'integer', Rule::exists('materiales', 'CODIGO')],
            'items.*.unidad'   => ['nullable', 'string', 'max:3'],
            'items.*.cantidad' => ['required', 'numeric', 'gt:0'],
            'items.*.precio'   => ['required', 'numeric', 'gt:0'],
        ], ['items.required' => 'No hay materiales cargados.'], [
            'items.*.material' => 'material', 'items.*.cantidad' => 'cantidad', 'items.*.precio' => 'precio unitario',
        ]);
    }

    private function cabecera(array $d): array
    {
        $total = collect($d['items'])->sum(fn ($i) => (float) $i['cantidad'] * (float) $i['precio']);

        return ['FECHA' => $d['fecha'], 'PROVEEDOR' => $d['proveedor'], 'NUMERO' => $d['numero'] ?? null,
            'BULTOS' => $d['bultos'] ?? 0, 'IMP-TOTAL' => round($total, 3)];
    }

    /** Reemplaza los ítems, ajusta STOCK_MP por la diferencia de cada material y regenera los movimientos tipo R. */
    private function grabarItems(int $nro, array $d, $anteriores): void
    {
        $unidades = DB::table('materiales')->pluck('IdUnidad', 'CODIGO');

        // Primero se arma todo en memoria; recién después se borra y se graba (MyISAM no tiene rollback).
        $delta = [];
        foreach ($anteriores as $a) {
            $delta[$a->MATERIAL] = ($delta[$a->MATERIAL] ?? 0) - (float) $a->CANTIDAD;
        }
        $items = $movs = [];
        foreach ($d['items'] as $it) {
            $mat = (int) $it['material'];
            $unidad = ($it['unidad'] ?? null) ?: ($unidades[$mat] ?? null);
            $items[] = ['NRO-REM' => $nro, 'MATERIAL' => $mat, 'CANTIDAD' => (int) round($it['cantidad']),
                'IMP-UNIT' => (float) $it['precio'], 'IMP-TOTAL' => round((float) $it['cantidad'] * (float) $it['precio'], 3), 'IdUnidad' => $unidad];
            $movs[] = ['MATERIAL' => $mat, 'IDUNIDAD' => $unidad, 'CANTIDAD' => (float) $it['cantidad'],
                'FECHA' => $d['fecha'], 'REMITO' => $nro, 'TIPO_MOV' => 'R', 'SENTIDO' => 'E'];
            $delta[$mat] = ($delta[$mat] ?? 0) + (float) $it['cantidad'];
        }

        DB::table('remitos prv items')->where('NRO-REM', $nro)->delete();
        DB::table('stock_mp_mov')->where('REMITO', $nro)->where('TIPO_MOV', 'R')->delete();
        DB::table('remitos prv items')->insert($items);
        DB::table('stock_mp_mov')->insert($movs);
        foreach ($delta as $mat => $cant) {
            if ($cant != 0) {
                Stock::moverMaterial((int) $mat, $unidades[$mat] ?? null, $cant, $d['fecha'], 'R', ['sin_negativo' => true, 'sin_movimiento' => true]);
            }
        }
    }

    private function datosVista(?object $rem, $items): array
    {
        return [
            'rem'         => $rem,
            'items'       => $items,
            'proveedores' => DB::table('proveedores')->orderBy('RAZON-SOCIAL')->get(['CODIGO', 'RAZON-SOCIAL', 'DIRECCION', 'TELEFONO', 'CUIT']),
            'materiales'  => DB::table('materiales')->orderBy('DESCRIPCION')->get(['CODIGO', 'DESCRIPCION', 'IdUnidad', 'Pcio_Costo']),
            'volver'      => route('mat-ingreso.index', session(self::FILTROS, [])),
        ];
    }
}
