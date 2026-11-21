<?php

namespace App\Informes\Materiales;

use App\Informes\Informe;
use App\Informes\Resultado;
use Illuminate\Support\Facades\DB;

/**
 * Stock histórico de materias primas a una fecha (InfSHisMP.frm): inventario auditado (STOCK_MP_REAL_20090630)
 * más los movimientos de STOCK_MP_MOV hasta la fecha ("Stock_MP_Hist"), valorizado al costo actual.
 */
class StockHistoricoMateriales extends Informe
{
    public string $codigo = 'mat-inf-stock-historico';
    public string $titulo = 'Stock histórico de materiales';
    public string $vb = 'InfSHisMP.frm';
    public bool $vertical = true;
    private const BASE = '2009-06-30';

    public function filtros(): array
    {
        return ['fecha' => ['tipo' => 'fecha', 'label' => 'A la fecha', 'requerido' => true, 'defecto' => fn () => now()->toDateString()]];
    }

    public function resultado(array $f): Resultado
    {
        if ($f['fecha'] < self::BASE) {
            return new Resultado(['x' => ['label' => '']], [], notas: ['El stock histórico solo puede calcularse desde el 30/06/2009 (fecha del inventario auditado).']);
        }
        $audit = DB::table('stock_mp_real_20090630')->get()->keyBy('MATERIAL');
        $movs = DB::table('stock_mp_mov')
            ->whereDate('FECHA', '>', self::BASE)->whereDate('FECHA', '<=', $f['fecha'])
            ->groupBy('MATERIAL')
            ->selectRaw("MATERIAL, SUM(CASE WHEN SENTIDO = 'S' THEN -ABS(CANTIDAD) ELSE ABS(CANTIDAD) END) cant")
            ->pluck('cant', 'MATERIAL');

        $filas = DB::table('materiales')->orderBy('DESCRIPCION')->get(['CODIGO', 'DESCRIPCION', 'IdUnidad', 'Pcio_Costo'])
            ->map(function ($m) use ($audit, $movs) {
                $stock = (float) ($audit[$m->CODIGO]->CANTIDAD ?? 0) + (float) ($movs[$m->CODIGO] ?? 0);
                return ['material' => $m->DESCRIPCION, 'unidad' => $m->IdUnidad, 'stock' => $stock,
                    'costo' => (float) $m->Pcio_Costo, 'valor' => $stock * (float) $m->Pcio_Costo];
            });

        return new Resultado([
            'material' => ['label' => 'Material'], 'unidad' => ['label' => 'Unidad'], 'stock' => ['label' => 'Stock', 'tipo' => 'decimal'],
            'costo' => ['label' => 'Costo unit.', 'tipo' => 'importe'], 'valor' => ['label' => 'Valorizado', 'tipo' => 'importe', 'total' => true],
        ], $filas);
    }
}
