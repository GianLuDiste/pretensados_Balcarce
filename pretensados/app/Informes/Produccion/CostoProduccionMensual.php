<?php

namespace App\Informes\Produccion;

use App\Informes\Informe;
use App\Informes\Resultado;
use App\Services\Stock;
use Illuminate\Support\Facades\DB;

/** Costo de la producción de un período valorizada con una lista de costos (InfCosPM.frm de Fábrica). */
class CostoProduccionMensual extends Informe
{
    public string $codigo = 'pro-inf-costo-produccion';
    public string $titulo = 'Costo de producción mensual';
    public string $vb = 'InfCosPM.frm';

    public function filtros(): array
    {
        return self::desdeMesActual() + [
            'lista' => ['tipo' => 'select', 'label' => 'Lista de costos', 'requerido' => true, 'defecto' => fn () => Stock::listaActiva(),
                'opciones' => fn () => DB::table('costos')->orderByDesc('CODIGO')->pluck('DESCRIPCION', 'CODIGO')->all()],
        ];
    }

    public function resultado(array $f): Resultado
    {
        [$d, $h] = self::rango($f);
        $costos = DB::table('costos items')->where('LISTA', $f['lista'])->pluck('COSTO', 'ARTICULO');
        $filas = DB::table('produccion diaria as p')
            ->leftJoin('articulos as a', 'a.CODIGO', '=', 'p.ARTICULO')
            ->leftJoin('articulos_tipos as t', 't.IdTipo_Articulo', '=', 'a.IdTipo_Articulo')
            ->whereBetween(DB::raw('DATE(p.FECHA)'), [$d, $h])
            ->groupBy('t.Descripcion', 'p.ARTICULO', 'a.IDENTIFICACION')
            ->orderBy('t.Descripcion')->orderBy('a.IDENTIFICACION')
            ->selectRaw('t.Descripcion as tipo, p.ARTICULO as art, a.IDENTIFICACION as articulo,
                SUM(p.`CANT-T1`) t1, SUM(p.`CANT-T2`) t2, SUM(p.`CANT-T3`) t3, SUM(p.`CANT-T4`) t4,
                SUM(p.`CANT-T1` + p.`CANT-T2` + p.`CANT-T3` + p.`CANT-T4`) cant')
            ->get()
            ->filter(fn ($r) => $r->cant > 0)
            ->map(function ($r) use ($costos) {
                $r->costo = (float) ($costos[$r->art] ?? 0);
                $r->total = $r->costo * $r->cant;
                return $r;
            });

        return new Resultado([
            'tipo' => ['label' => 'Tipo'], 'articulo' => ['label' => 'Artículo'],
            't1' => ['label' => '1º T', 'tipo' => 'entero', 'total' => true], 't2' => ['label' => '2º T', 'tipo' => 'entero', 'total' => true],
            't3' => ['label' => '3º T', 'tipo' => 'entero', 'total' => true], 't4' => ['label' => '4º T', 'tipo' => 'entero', 'total' => true],
            'cant' => ['label' => 'Total', 'tipo' => 'entero', 'total' => true],
            'costo' => ['label' => 'Costo unit.', 'tipo' => 'importe'], 'total' => ['label' => 'Costo total', 'tipo' => 'importe', 'total' => true],
        ], $filas, agrupar: 'tipo');
    }
}
