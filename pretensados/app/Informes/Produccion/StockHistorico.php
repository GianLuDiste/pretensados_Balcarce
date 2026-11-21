<?php

namespace App\Informes\Produccion;

use App\Informes\Informe;
use App\Informes\Resultado;
use Illuminate\Support\Facades\DB;

/**
 * Stock histórico de artículos a una fecha (InfSHis.frm): stock auditado (STOCK_REAL_20090630, o 0 al 30/06/2010)
 * más los movimientos de STOCK_ART_MOV hasta la fecha ("Stock_Art_Hist" por tipo: producción, ventas, ajustes,
 * roturas, devoluciones, ensayos, obras y entregas). El signo lo da el SENTIDO de cada movimiento.
 */
class StockHistorico extends Informe
{
    public string $codigo = 'pro-inf-stock-historico';
    public string $titulo = 'Stock histórico de artículos';
    public string $vb = 'InfSHis.frm';
    public bool $vertical = true;
    private const BASE = '2010-06-30';

    public function filtros(): array
    {
        return ['fecha' => ['tipo' => 'fecha', 'label' => 'A la fecha', 'requerido' => true, 'defecto' => fn () => now()->toDateString()]];
    }

    public function resultado(array $f): Resultado
    {
        if ($f['fecha'] < self::BASE) {
            return new Resultado(['x' => ['label' => '']], [], notas: ['El stock histórico solo puede calcularse desde el 30/06/2010 (fecha del último inventario auditado).']);
        }
        $audit = DB::table('stock_real_20090630')->get()->keyBy('ARTICULO');
        $movs = DB::table('stock_art_mov')
            ->whereDate('FECHA', '>=', self::BASE)->whereDate('FECHA', '<=', $f['fecha'])
            ->groupBy('ARTICULO', 'TIPO_MOV')
            ->selectRaw("ARTICULO, TIPO_MOV, SUM(CASE WHEN SENTIDO = 'S' THEN -ABS(CANTIDAD) ELSE ABS(CANTIDAD) END) cant")
            ->get()->groupBy('ARTICULO');

        $filas = DB::table('articulos as a')->leftJoin('tipos de articulo as t', 't.CODIGO', '=', 'a.TIPO')
            ->orderBy('t.DESCRIPCION')->orderBy('a.IDENTIFICACION')
            ->get(['a.CODIGO', 'a.IDENTIFICACION', 'a.DESCRIPCION', 'a.COSTO', 't.DESCRIPCION as tipo'])
            ->map(function ($a) use ($audit, $movs) {
                $m = ($movs[$a->CODIGO] ?? collect())->pluck('cant', 'TIPO_MOV');
                $base = (float) ($audit[$a->CODIGO]->CANTIDAD ?? 0);
                return (object) [
                    'tipo' => $a->tipo, 'articulo' => $a->IDENTIFICACION, 'descripcion' => $a->DESCRIPCION,
                    'produccion' => (float) ($m['P'] ?? 0), 'ventas' => -(float) ($m['R'] ?? 0),
                    'ajustes' => (float) ($m['A'] ?? 0), 'otros' => (float) $m->except(['P', 'R', 'A'])->sum(),
                    'stock' => $base + (float) $m->sum(),
                    'valor' => ($base + (float) $m->sum()) * (float) $a->COSTO,
                ];
            })
            ->filter(fn ($r) => $r->stock != 0)->values();

        return new Resultado([
            'tipo' => ['label' => 'Tipo'], 'articulo' => ['label' => 'Artículo'], 'descripcion' => ['label' => 'Descripción'],
            'produccion' => ['label' => 'Producción', 'tipo' => 'cantidad'], 'ventas' => ['label' => 'Ventas', 'tipo' => 'cantidad'],
            'ajustes' => ['label' => 'Ajustes', 'tipo' => 'cantidad'], 'otros' => ['label' => 'Bajas / dev. / obras', 'tipo' => 'cantidad'],
            'stock' => ['label' => 'Stock', 'tipo' => 'cantidad', 'total' => true],
            'valor' => ['label' => 'Valorizado (costo actual)', 'tipo' => 'importe', 'total' => true],
        ], $filas, agrupar: 'tipo', notas: ['Movimientos acumulados desde el 30/06/2010.']);
    }
}
