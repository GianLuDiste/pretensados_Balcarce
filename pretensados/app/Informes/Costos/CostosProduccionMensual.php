<?php

namespace App\Informes\Costos;

use App\Informes\Informe;
use App\Informes\Resultado;
use App\Services\CostoArticulos;
use Illuminate\Support\Facades\DB;

/**
 * Informe de costos de producción mensual del Sistema Costos (Costos\InfCosPM.frm): lo producido en el período
 * valorizado con el costo que calcula el Sistema de Costos (insumos y fórmulas de precio + porcentajes del cómputo).
 */
class CostosProduccionMensual extends Informe
{
    public string $codigo = 'cos-inf-produccion';
    public string $titulo = 'Costos de producción mensual (Sistema de Costos)';
    public string $vb = 'Costos\InfCosPM.frm';

    public function filtros(): array
    {
        return self::desdeMesActual();
    }

    public function resultado(array $f): Resultado
    {
        [$d, $h] = self::rango($f);
        $costos = CostoArticulos::calcular();
        $filas = DB::table('produccion diaria as p')
            ->join('articulos as a', 'a.CODIGO', '=', 'p.ARTICULO')
            ->leftJoin('articulos_tipos as t', 't.IdTipo_Articulo', '=', 'a.IdTipo_Articulo')
            ->whereBetween(DB::raw('DATE(p.FECHA)'), [$d, $h])
            ->groupBy('p.ARTICULO', 'a.IDENTIFICACION', 't.Descripcion')
            ->orderBy('t.Descripcion')->orderBy('a.IDENTIFICACION')
            ->selectRaw('p.ARTICULO art, t.Descripcion tipo, a.IDENTIFICACION articulo,
                SUM(p.`CANT-T1` + p.`CANT-T2` + p.`CANT-T3` + p.`CANT-T4`) cant')
            ->get()->filter(fn ($r) => $r->cant > 0)
            ->map(function ($r) use ($costos) {
                $r->costo = $costos[$r->art] ?? 0;
                $r->total = $r->costo * $r->cant;
                return $r;
            });

        return new Resultado([
            'tipo' => ['label' => 'Tipo'], 'articulo' => ['label' => 'Artículo'], 'cant' => ['label' => 'Cantidad', 'tipo' => 'entero', 'total' => true],
            'costo' => ['label' => 'Costo unit.', 'tipo' => 'importe'], 'total' => ['label' => 'Costo total', 'tipo' => 'importe', 'total' => true],
        ], $filas, agrupar: 'tipo', notas: ['Costo unitario calculado con los insumos de cada artículo y las fórmulas de precio de los materiales.']);
    }
}
