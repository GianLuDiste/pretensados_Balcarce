<?php

namespace App\Informes\Materiales;

use App\Informes\Informe;
use App\Informes\Resultado;
use Illuminate\Support\Facades\DB;

/** Consumo de materiales por producción en un período, valorizado al costo actual (ConsumoMPPer.frm, reporte InfConsMP). */
class ConsumoEntreFechas extends Informe
{
    public string $codigo = 'mat-consumo-fechas';
    public string $titulo = 'Consumo de materiales entre fechas';
    public string $vb = 'ConsumoMPPer.frm';
    public bool $vertical = true;

    public function filtros(): array
    {
        return self::desdeMesActual();
    }

    public function resultado(array $f): Resultado
    {
        [$d, $h] = self::rango($f);
        $filas = DB::table('stock_mp_mov as m')->leftJoin('materiales as mt', 'mt.CODIGO', '=', 'm.MATERIAL')
            ->where('m.TIPO_MOV', 'P')->whereBetween(DB::raw('DATE(m.FECHA)'), [$d, $h])
            ->groupBy('m.MATERIAL', 'm.IDUNIDAD', 'mt.DESCRIPCION', 'mt.Pcio_Costo')
            ->orderBy('mt.DESCRIPCION')
            ->selectRaw('mt.DESCRIPCION material, -SUM(m.CANTIDAD) cantidad, m.IDUNIDAD unidad, mt.Pcio_Costo costo,
                -SUM(m.CANTIDAD) * COALESCE(mt.Pcio_Costo, 0) importe')
            ->get();

        return new Resultado([
            'material' => ['label' => 'Material'], 'cantidad' => ['label' => 'Cantidad', 'tipo' => 'decimal'], 'unidad' => ['label' => 'Unidad'],
            'costo' => ['label' => 'Costo unit.', 'tipo' => 'importe'], 'importe' => ['label' => 'Importe', 'tipo' => 'importe', 'total' => true],
        ], $filas);
    }
}
