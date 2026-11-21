<?php

namespace App\Http\Controllers\Produccion;

use App\Http\Controllers\Controller;
use App\Services\Stock;
use Illuminate\Http\Request;
use Illuminate\Support\Facades\DB;

/**
 * Producción diaria (prodia.frm): cantidades producidas por artículo y turno en una fecha.
 * Al grabar, igual que el VB:
 *   - el día tiene un Nº de lote (CONTADOR LOTES); los movimientos del lote se regeneran
 *   - entra al stock lo producido (STOCKS, STOCK_ART, STOCK_ART_MOV tipo P)
 *   - salen del stock de materias primas los insumos del artículo (Detalle_Insumos = ARTICULOS_INSUMOS × cantidad)
 *     (STOCK_MP sin bajar de 0, STOCK_MP_MOV tipo P agrupado por material)
 *   - STOCK HISTORICO con la fecha del día de carga (Date del VB)
 */
class ProduccionDiariaController extends Controller
{
    public function index(Request $r)
    {
        $fecha = $r->validate(['fecha' => ['nullable', 'date']])['fecha'] ?? now()->toDateString();
        $prod = DB::table('produccion diaria')->whereDate('FECHA', $fecha)->get()->keyBy('ARTICULO');

        return view('produccion.diaria', [
            'fecha'     => $fecha,
            'lote'      => $prod->first()?->Lote,
            'articulos' => DB::table('articulos')->orderBy('IDENTIFICACION')->get(['CODIGO', 'IDENTIFICACION', 'DESCRIPCION']),
            'prod'      => $prod,
        ]);
    }

    public function store(Request $r)
    {
        $this->grilla($r);
        $d = $r->validate([
            'fecha'     => ['required', 'date'],
            'items'     => ['nullable', 'array'],
            'items.*.*' => ['nullable', 'integer', 'min:0'],
        ], [], ['items.*.*' => 'cantidad']);
        $fecha = $d['fecha'];
        $items = $d['items'] ?? [];

        $existentes = DB::table('produccion diaria')->whereDate('FECHA', $fecha)->get()->keyBy('ARTICULO');
        $lote = $existentes->first()?->Lote;
        if (! $lote) {
            DB::table('contador lotes')->increment('ULTIMO');
            $lote = (int) DB::table('contador lotes')->value('ULTIMO');
        }

        // Los movimientos del lote se regeneran completos
        DB::table('stock_mp_mov')->where('LOTE_PROD', $lote)->where('TIPO_MOV', 'P')->delete();
        DB::table('stock_art_mov')->where('LOTE_PROD', $lote)->where('TIPO_MOV', 'P')->delete();

        $consumo = [];   // material => [unidad, cantidad usada en todo el lote]
        $hoy = now()->toDateString();
        $n = 0;

        $codigos = collect(array_keys($items))->map(fn ($k) => (int) $k)->merge($existentes->keys())->unique();
        foreach ($codigos as $art) {
            $t = array_map('intval', array_replace(['t1' => 0, 't2' => 0, 't3' => 0, 't4' => 0], array_filter($items[$art] ?? [], fn ($v) => $v !== null)));
            $total = $t['t1'] + $t['t2'] + $t['t3'] + $t['t4'];
            $ant = 0;
            if ($e = $existentes[$art] ?? null) {
                $ant = (int) $e->{'CANT-T1'} + (int) $e->{'CANT-T2'} + (int) $e->{'CANT-T3'} + (int) $e->{'CANT-T4'};
                DB::table('produccion diaria')->whereDate('FECHA', $fecha)->where('ARTICULO', $art)
                    ->update(['CANT-T1' => $t['t1'], 'CANT-T2' => $t['t2'], 'CANT-T3' => $t['t3'], 'CANT-T4' => $t['t4']]);
            } elseif ($total > 0) {
                DB::table('produccion diaria')->insert(['FECHA' => $fecha, 'ARTICULO' => $art,
                    'CANT-T1' => $t['t1'], 'CANT-T2' => $t['t2'], 'CANT-T3' => $t['t3'], 'CANT-T4' => $t['t4'], 'Lote' => $lote]);
            } else {
                continue;
            }
            $n++;

            // Stock del artículo: STOCK_ART y STOCKS por la diferencia; el movimiento del lote por el total
            $delta = $total - $ant;
            $sa = DB::table('stock_art')->where('ARTICULO', $art)->first();
            if (! $sa) {
                DB::table('stock_art')->insert(['ARTICULO' => $art, 'CANTIDAD' => $total, 'FECHA' => $fecha]);
            } else {
                DB::table('stock_art')->where('ARTICULO', $art)->update(['CANTIDAD' => (float) $sa->CANTIDAD + $delta,
                    'FECHA' => max($fecha, substr((string) $sa->FECHA, 0, 10))]);
            }
            if ($total > 0) {
                DB::table('stock_art_mov')->insert(['ARTICULO' => $art, 'CANTIDAD' => $total, 'FECHA' => $fecha, 'REMITO' => 0,
                    'LOTE_PROD' => $lote, 'TIPO_MOV' => 'P', 'SENTIDO' => 'E']);
            }
            $sto = DB::table('stocks')->where('ARTICULO', $art)->first();
            if (! $sto) {
                $hay = $total;
                DB::table('stocks')->insert(['ARTICULO' => $art, 'STOCK-INI' => $total, 'STOCK-ACT' => $total]);
            } else {
                $hay = max(0, (float) $sto->{'STOCK-ACT'} + $delta);
                DB::table('stocks')->where('ARTICULO', $art)->update(['STOCK-ACT' => $hay]);
            }
            Stock::historico($art, $hoy, $hay);

            // Insumos: devuelve lo consumido antes (Ant) y descuenta lo nuevo (total)
            foreach (DB::table('articulos_insumos')->where('ARTICULO', $art)->get(['MATERIAL', 'CANTIDAD', 'IDUNIDAD']) as $ins) {
                $usado = (float) $ins->CANTIDAD * $total;
                Stock::moverMaterial((int) $ins->MATERIAL, $ins->IDUNIDAD, (float) $ins->CANTIDAD * $ant - $usado, $fecha, 'P',
                    ['sin_negativo' => true, 'sin_movimiento' => true]);
                $consumo[$ins->MATERIAL] ??= [$ins->IDUNIDAD, 0.0];
                $consumo[$ins->MATERIAL][1] += $usado;
            }
        }

        foreach ($consumo as $mat => [$unidad, $usado]) {
            if ($usado != 0) {
                DB::table('stock_mp_mov')->insert(['MATERIAL' => $mat, 'IDUNIDAD' => $unidad, 'CANTIDAD' => -$usado, 'FECHA' => $fecha,
                    'LOTE_PROD' => $lote, 'TIPO_MOV' => 'P', 'SENTIDO' => 'S']);
            }
        }

        return redirect()->route('pro-produccion.index', ['fecha' => $fecha])
            ->with('ok', "Producción del " . \Illuminate\Support\Carbon::parse($fecha)->format('d/m/Y') . " grabada (lote {$lote}, {$n} artículo(s)).");
    }
}
