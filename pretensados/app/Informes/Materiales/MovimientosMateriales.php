<?php

namespace App\Informes\Materiales;

use App\Informes\Informe;
use App\Informes\Resultado;
use Illuminate\Support\Facades\DB;

/** Movimientos de stock de materias primas en un período ("Stock_Movimientos_MP", InfMovMP.frm). */
class MovimientosMateriales extends Informe
{
    public string $codigo = 'mat-inf-movimientos';
    public string $titulo = 'Movimiento de materiales';
    public string $vb = 'InfMovMP.frm';

    public function filtros(): array
    {
        return self::desdeMesActual() + [
            'motivo' => ['tipo' => 'select', 'label' => 'Tipo de movimiento',
                'opciones' => fn () => DB::table('motivos_stock_mp')->orderBy('Descripcion')->pluck('Descripcion', 'IdMotivo')->all()],
            'material' => ['tipo' => 'select', 'label' => 'Material', 'opciones' => self::materiales()],
        ];
    }

    public function resultado(array $f): Resultado
    {
        [$d, $h] = self::rango($f);
        $filas = DB::table('stock_mp_mov as m')
            ->leftJoin('materiales as mt', 'mt.CODIGO', '=', 'm.MATERIAL')
            ->leftJoin('motivos_stock_mp as mo', 'mo.IdMotivo', '=', 'm.TIPO_MOV')
            ->whereBetween(DB::raw('DATE(m.FECHA)'), [$d, $h])
            ->when($f['motivo'], fn ($q, $v) => $q->where('m.TIPO_MOV', $v))
            ->when($f['material'], fn ($q, $v) => $q->where('m.MATERIAL', $v))
            ->orderBy('mo.Descripcion')->orderBy('m.FECHA')->orderBy('mt.DESCRIPCION')
            ->selectRaw("COALESCE(mo.Descripcion, m.TIPO_MOV) motivo, m.FECHA fecha, mt.DESCRIPCION material,
                CASE WHEN m.SENTIDO = 'S' THEN -ABS(m.CANTIDAD) ELSE ABS(m.CANTIDAD) END cantidad, m.IDUNIDAD unidad,
                CASE m.TIPO_MOV WHEN 'O' THEN m.IdRem_Obra WHEN 'V' THEN m.IdRem_Vta WHEN 'R' THEN m.REMITO END comprobante,
                m.LOTE_PROD lote, m.Observaciones obs")
            ->get();

        return new Resultado([
            'motivo' => ['label' => 'Motivo'], 'fecha' => ['label' => 'Fecha', 'tipo' => 'fecha'], 'material' => ['label' => 'Material'],
            'cantidad' => ['label' => 'Cantidad', 'tipo' => 'decimal'], 'unidad' => ['label' => 'Unidad'],
            'comprobante' => ['label' => 'Remito / obra'], 'lote' => ['label' => 'Lote'], 'obs' => ['label' => 'Observaciones'],
        ], $filas, agrupar: 'motivo');
    }
}
