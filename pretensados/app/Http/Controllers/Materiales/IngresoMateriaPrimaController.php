<?php

namespace App\Http\Controllers\Materiales;

use App\Http\Controllers\Controller;
use App\Services\Stock;
use App\Support\EstadoOc;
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
 * Generado desde una OC de Compras (remitos prv.IdOC): un renglón por renglón de la OC, con lo pedido, lo ya recibido
 * en otros ingresos y lo "Recibido" ahora; al grabar, modificar o borrar se recalcula el estado de la OC (EstadoOc).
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

    /** Ingreso precargado con los renglones de una OC de Compras: «Recibido» propone lo que falta recibir. */
    public function desdeOc(int $idOc)
    {
        $oc = $this->ocRecibible($idOc);
        if (is_string($oc)) {
            return back()->withErrors(['oc' => $oc]);
        }

        return view('materiales.ingresos_form', $this->datosVista(null, collect()) + $this->datosOc($oc, null, collect()));
    }

    public function store(Request $r)
    {
        if ($r->filled('id_oc')) {
            $oc = $this->ocRecibible((int) $r->input('id_oc'));
            if (is_string($oc)) {
                return back()->withInput()->withErrors(['oc' => $oc]);
            }
            $d = $this->validarDesdeOc($r, $oc);
        } else {
            $d = $this->validar($r);
        }
        DB::table('contador remitos prv')->increment('ULTIMO');
        $nro = (int) DB::table('contador remitos prv')->value('ULTIMO');
        DB::table('remitos prv')->insert(['NRO-INT' => $nro] + $this->cabecera($d));
        $this->grabarItems($nro, $d, collect());
        $this->actualizarOc($d['id_oc'] ?? null);

        return redirect()->route('mat-ingreso.edit', $nro)->with('ok', "Remito de proveedor Nº interno {$nro} grabado. Se actualizó el stock de materias primas."
            . (isset($d['id_oc']) ? ' La OC quedó ' . EstadoOc::nombre(DB::table('oc')->where('IdOC', $d['id_oc'])->value('IdStatus')) . '.' : ''));
    }

    public function edit(int $nro)
    {
        $rem = $this->buscar($nro);
        $items = $this->items($nro);
        $oc = $rem->IdOC ? DB::table('oc')->where('IdOC', $rem->IdOC)->first() : null;

        return view('materiales.ingresos_form', $this->datosVista($rem, $items) + ($oc ? $this->datosOc($oc, $nro, $items) : []));
    }

    public function update(Request $r, int $nro)
    {
        $rem = $this->buscar($nro);
        $oc = $rem->IdOC ? DB::table('oc')->where('IdOC', $rem->IdOC)->first() : null;
        $d = $oc ? $this->validarDesdeOc($r, $oc) : $this->validar($r);
        $anteriores = $this->items($nro);
        DB::table('remitos prv')->where('NRO-INT', $nro)->update($this->cabecera($d));
        $this->grabarItems($nro, $d, $anteriores);
        $this->actualizarOc($rem->IdOC);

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
        $this->actualizarOc($rem->IdOC ?? null);

        return redirect(route('mat-ingreso.index', session(self::FILTROS, [])))->with('ok', "Remito Nº interno {$nro} eliminado y descontado del stock.");
    }

    // ------------------------------------------------------------------

    private function consulta(Request $r)
    {
        $f = $r->validate(['desde' => ['nullable', 'date'], 'hasta' => ['nullable', 'date'], 'proveedor' => ['nullable', 'integer'], 'numero' => ['nullable', 'integer']]);

        return DB::table('remitos prv as r')->leftJoin('proveedores as p', 'p.CODIGO', '=', 'r.PROVEEDOR')
            ->leftJoin('oc as o', 'o.IdOC', '=', 'r.IdOC')
            ->when($f['desde'] ?? null, fn ($q, $v) => $q->whereDate('r.FECHA', '>=', $v))
            ->when($f['hasta'] ?? null, fn ($q, $v) => $q->whereDate('r.FECHA', '<=', $v))
            ->when($f['proveedor'] ?? null, fn ($q, $v) => $q->where('r.PROVEEDOR', $v))
            ->when($f['numero'] ?? null, fn ($q, $v) => $q->where(fn ($w) => $w->where('r.NUMERO', $v)->orWhere('r.NRO-INT', $v)))
            ->orderByDesc('r.FECHA')->orderByDesc('r.NRO-INT')
            ->select('r.*', 'p.RAZON-SOCIAL as PROVEEDOR_NOMBRE', 'o.NroCbte as OC_NRO');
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

    /** La OC, o el motivo por el que no se le puede generar un ingreso. */
    private function ocRecibible(int $idOc): object|string
    {
        $oc = DB::table('oc')->where('IdOC', $idOc)->first() ?? abort(404);
        if (! EstadoOc::recibible($oc->IdStatus)) {
            return "La OC Nº {$oc->NroCbte} está " . EstadoOc::nombre($oc->IdStatus) . ': no se le puede generar un ingreso.';
        }
        if (DB::table('oc_items')->where('IdOC', $idOc)->whereNull('IdMaterial')->exists()) {
            return "La OC Nº {$oc->NroCbte} tiene renglones sin materia prima: completalos en la OC antes de generar el ingreso.";
        }

        return $oc;
    }

    /** Datos del formulario en modo OC: renglones con lo pedido, lo recibido en otros ingresos y lo recibido en este. */
    private function datosOc(object $oc, ?int $nro, $items): array
    {
        $otros = EstadoOc::recibidoPorRenglon($oc->IdOC, $nro);
        $esteIngreso = $items->keyBy('Nro_Renglon_OC');
        $renglones = DB::table('oc_items as i')->leftJoin('materiales as m', 'm.CODIGO', '=', 'i.IdMaterial')
            ->where('i.IdOC', $oc->IdOC)->orderBy('i.Nro_Renglon')
            ->get(['i.Nro_Renglon', 'i.IdMaterial', 'i.IdUnidad', 'i.Cantidad', 'i.Precio_Unitario', 'i.Observaciones', 'm.DESCRIPCION', 'm.IdUnidad as UNIDAD_MAT'])
            ->map(function ($r) use ($otros, $esteIngreso, $nro) {
                $r->RECIBIDO_OTROS = $otros[$r->Nro_Renglon] ?? 0.0;
                $propio = $esteIngreso[$r->Nro_Renglon] ?? null;
                // Alta: propone lo que falta recibir. Modificación: lo recibido en este ingreso.
                $r->RECIBIDO = $nro ? (float) ($propio->Cant_Recibida ?? $propio->CANTIDAD ?? 0) : max(0, (float) $r->Cantidad - $r->RECIBIDO_OTROS);
                $r->PRECIO = $propio ? (float) $propio->{'IMP-UNIT'} : (float) $r->Precio_Unitario;

                return $r;
            });

        return ['oc' => $oc, 'renglonesOc' => $renglones];
    }

    /** Validación del ingreso generado desde una OC: proveedor y materiales salen de la OC; renglones en 0 no se graban. */
    private function validarDesdeOc(Request $r, object $oc): array
    {
        $renglones = DB::table('oc_items')->where('IdOC', $oc->IdOC)->get()->keyBy('Nro_Renglon');
        $d = $r->validate([
            'fecha'            => ['required', 'date'],
            'numero'           => ['nullable', 'integer', 'min:0'],
            'bultos'           => ['nullable', 'integer', 'min:0'],
            'items'            => ['required', 'array', 'min:1'],
            'items.*.renglon'  => ['required', 'integer', Rule::in($renglones->keys()->all())],
            'items.*.cantidad' => ['required', 'numeric', 'min:0'],
            'items.*.precio'   => ['nullable', 'numeric'],
        ], [
            'items.*.cantidad.required' => 'Renglón :position: cargá lo recibido (0 si no llegó).',
            'items.*.cantidad.min'      => 'Renglón :position: lo recibido no puede ser negativo.',
        ], ['items.*.cantidad' => 'recibido', 'items.*.precio' => 'precio unitario']);

        $errores = [];
        $items = [];
        foreach (array_values($d['items']) as $n => $it) {
            if ((float) $it['cantidad'] <= 0) continue;
            if ((float) ($it['precio'] ?? 0) <= 0) {
                $errores['items.' . $n . '.precio'] = 'Renglón ' . ($n + 1) . ': el precio unitario debe ser mayor que 0.';
            }
            $oi = $renglones[(int) $it['renglon']];
            $items[] = ['material' => $oi->IdMaterial, 'unidad' => null, 'cantidad' => $it['cantidad'], 'precio' => $it['precio'], 'renglon' => (int) $it['renglon']];
        }
        if (! $items) {
            $errores['items'] = 'Cargá lo recibido en al menos un renglón.';
        }
        if ($errores) {
            throw \Illuminate\Validation\ValidationException::withMessages($errores);
        }

        return ['fecha' => $d['fecha'], 'numero' => $d['numero'] ?? null, 'bultos' => $d['bultos'] ?? null,
            'proveedor' => $oc->IdProveedor, 'id_oc' => (int) $oc->IdOC, 'items' => $items];
    }

    private function actualizarOc(?int $idOc): void
    {
        if ($idOc) EstadoOc::recalcular($idOc);
    }

    private function cabecera(array $d): array
    {
        $total = collect($d['items'])->sum(fn ($i) => (float) $i['cantidad'] * (float) $i['precio']);

        return ['FECHA' => $d['fecha'], 'PROVEEDOR' => $d['proveedor'], 'NUMERO' => $d['numero'] ?? null,
            'BULTOS' => $d['bultos'] ?? 0, 'IMP-TOTAL' => round($total, 3), 'IdOC' => $d['id_oc'] ?? null];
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
                'IMP-UNIT' => (float) $it['precio'], 'IMP-TOTAL' => round((float) $it['cantidad'] * (float) $it['precio'], 3), 'IdUnidad' => $unidad,
                'Nro_Renglon_OC' => $it['renglon'] ?? null, 'Cant_Recibida' => (float) $it['cantidad']];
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
