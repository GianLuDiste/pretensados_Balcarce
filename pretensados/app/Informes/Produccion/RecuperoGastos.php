<?php

namespace App\Informes\Produccion;

use App\Informes\Informe;
use App\Informes\Resultado;
use Illuminate\Support\Facades\DB;

/**
 * Recupero de gastos (InfRecGt.frm): por artículo producido en el período, cuánto se recupera de
 * mano de obra, gas, gastos generales y amortización según su composición de costo.
 * Consultas del VB reconstruidas: "Produccion del Periodo", "Subtotal_MO" (insumos ES_MOBRA = S),
 * "Subtotal_Gas" (insumo GAS) y "Subtotal_Insumos" (todos los insumos).
 */
class RecuperoGastos extends Informe
{
    public string $codigo = 'pro-inf-recupero';
    public string $titulo = 'Recupero de gastos';
    public string $vb = 'InfRecGt.frm';

    public function filtros(): array
    {
        return self::desdeMesActual();
    }

    public function resultado(array $f): Resultado
    {
        [$d, $h] = self::rango($f);
        $gas = DB::table('materiales')->where('DESCRIPCION', 'GAS')->pluck('CODIGO')->all();
        $ins = DB::table('articulos_insumos')
            ->selectRaw("ARTICULO,
                SUM(CASE WHEN ES_MOBRA = 'S' THEN PCIO_TOTAL ELSE 0 END) mo,
                SUM(CASE WHEN MATERIAL IN (" . (implode(',', array_map('intval', $gas)) ?: '0') . ") THEN PCIO_TOTAL ELSE 0 END) gas,
                SUM(PCIO_TOTAL) insumos")
            ->groupBy('ARTICULO')->get()->keyBy('ARTICULO');

        $filas = DB::table('produccion diaria as p')
            ->join('articulos as a', 'a.CODIGO', '=', 'p.ARTICULO')
            ->leftJoin('articulos_tipos as t', 't.IdTipo_Articulo', '=', 'a.IdTipo_Articulo')
            ->leftJoin('articulos_totales as tt', 'tt.ARTICULO', '=', 'p.ARTICULO')
            ->whereBetween(DB::raw('DATE(p.FECHA)'), [$d, $h])
            ->groupBy('p.ARTICULO', 'a.IDENTIFICACION', 't.Descripcion', 'tt.GGRALES_XUNI_PORC_BASE', 'tt.AMORT_XUNI_BASE')
            ->orderBy('t.Descripcion')->orderBy('a.IDENTIFICACION')
            ->selectRaw('p.ARTICULO art, a.IDENTIFICACION articulo, t.Descripcion tipo,
                SUM(p.`CANT-T1` + p.`CANT-T2` + p.`CANT-T3` + p.`CANT-T4`) ct,
                COALESCE(tt.GGRALES_XUNI_PORC_BASE, 0) pgg, COALESCE(tt.AMORT_XUNI_BASE, 0) amort_u')
            ->get()
            ->map(function ($r) use ($ins) {
                $i = $ins[$r->art] ?? null;
                $r->mo_u = (float) ($i->mo ?? 0);
                $r->mo = $r->mo_u * $r->ct;
                $r->gas_u = (float) ($i->gas ?? 0);
                $r->gas = $r->gas_u * $r->ct;
                $r->gg = (float) ($i->insumos ?? 0) * $r->pgg / 100 * $r->ct;
                $r->amort = $r->amort_u * $r->ct;
                return $r;
            });

        return new Resultado([
            'tipo' => ['label' => 'Tipo'], 'articulo' => ['label' => 'Artículo'],
            'ct' => ['label' => 'Cant. producida', 'tipo' => 'entero', 'total' => true],
            'mo_u' => ['label' => 'M. obra unit.', 'tipo' => 'importe'], 'mo' => ['label' => 'M. obra total', 'tipo' => 'importe', 'total' => true],
            'gas_u' => ['label' => 'Gas unit.', 'tipo' => 'importe'], 'gas' => ['label' => 'Gas total', 'tipo' => 'importe', 'total' => true],
            'pgg' => ['label' => '% G. grales.', 'tipo' => 'porc'], 'gg' => ['label' => 'G. grales. total', 'tipo' => 'importe', 'total' => true],
            'amort_u' => ['label' => 'Amort. unit.', 'tipo' => 'importe'], 'amort' => ['label' => 'Amort. total', 'tipo' => 'importe', 'total' => true],
        ], $filas, agrupar: 'tipo');
    }
}
