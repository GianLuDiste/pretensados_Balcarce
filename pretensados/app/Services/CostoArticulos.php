<?php

namespace App\Services;

use App\Support\Formula;
use Illuminate\Support\Facades\DB;

/**
 * Cálculo del costo de los artículos con el Sistema de Costos (LCostos.CalcularCostosReNuevo del VB):
 *   1. Por cada insumo del artículo (ARTICULOS_INSUMOS): precio = fórmula de precio del tipo de artículo
 *      (MATERIALES.Formula_Pcio_<tipo>, con CANTIDAD_PRODUCIDA = 1) o CANTIDAD × PCIO_UNIT si no tiene fórmula.
 *   2. Costo = suma de los insumos.
 *   3. + gastos generales, impuestos y amortización (% de ARTICULOS_TOTALES) = Costo total
 *   4. + imprevistos y beneficio (% sobre el costo total) + flete = Costo final.
 */
class CostoArticulos
{
    /** IdTipo_Articulo → columna de fórmula de precio en MATERIALES (los demás: CANTIDAD × PCIO_UNIT). */
    public const FORMULA_PRECIO = [
        2 => 'Formula_Pcio_Cenefas', 3 => 'Formula_Pcio_CrucRet', 4 => 'Formula_Pcio_Mensulas', 6 => 'Formula_Pcio_TapaMod',
        7 => 'Formula_Pcio_Vinculos', 8 => 'Formula_Pcio_Anclajes', 9 => 'Formula_Pcio_Bases', 11 => 'Formula_Pcio_Dados',
        12 => 'Formula_Pcio_Lajas', 13 => 'Formula_Pcio_Mojones', 14 => 'Formula_Pcio_Postes', 15 => 'Formula_Pcio_Pilares',
        16 => 'Formula_Pcio_Perfil', 17 => 'Formula_Pcio_Plataf', 18 => 'Formula_Pcio_Vigas', 19 => 'Formula_Pcio_VigasPte',
    ];

    /** @return array<int, float> artículo => costo final (redondeado a 3 decimales) */
    public static function calcular(): array
    {
        $insumos = DB::table('articulos_insumos as i')
            ->join('articulos as a', 'a.CODIGO', '=', 'i.ARTICULO')
            ->join('materiales as m', 'm.CODIGO', '=', 'i.MATERIAL')
            ->select('i.ARTICULO', 'i.CANTIDAD', 'i.PCIO_UNIT', 'a.IdTipo_Articulo', 'm.*')
            ->get()->groupBy('ARTICULO');
        $totales = DB::table('articulos_totales')->get()->keyBy('ARTICULO');

        $costos = [];
        foreach (DB::table('articulos')->pluck('CODIGO') as $art) {
            if (! isset($insumos[$art])) { $costos[$art] = 0.0; continue; }

            $costo = 0.0;
            foreach ($insumos[$art] as $ins) {
                $col = self::FORMULA_PRECIO[(int) $ins->IdTipo_Articulo] ?? null;
                $formula = $col ? ($ins->{$col} ?? null) : null;
                $v = $formula
                    ? Formula::evaluar($formula, ['CANTIDAD_PRODUCIDA' => 1, 'CANTIDAD' => $ins->CANTIDAD, 'PCIO_UNITARIO' => $ins->PCIO_UNIT])
                    : null;
                // Si la fórmula no se puede evaluar, el VB dejaba 0 (On Error Resume Next)
                $costo += $v ?? ($formula ? 0 : (float) $ins->CANTIDAD * (float) $ins->PCIO_UNIT);
            }

            $t = $totales[$art] ?? null;
            $pct = fn ($c) => (float) ($t->{$c} ?? 0) / 100;
            $costoT = round($costo + $costo * $pct('GGRALES_XUNI_PORC_BASE') + $costo * $pct('IMPUESTOS_PORC_BASE') + $costo * $pct('AMORT_XUNI_PORC_BASE'), 3);
            $final = round($costoT + $costoT * $pct('IMPREVISTOS_PORC_BASE') + $costoT * $pct('BENEFICIO_PORC_BASE') + (float) ($t->FLETE_BASE ?? 0), 3);
            $costos[$art] = $final;
        }

        return $costos;
    }
}
