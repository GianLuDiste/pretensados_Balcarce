<?php

namespace App\Informes\Costos;

use App\Informes\Informe;
use App\Informes\Resultado;
use Illuminate\Support\Facades\DB;

/** Listado de artículos con su valor final del cómputo de costos ("Rpt_Articulos_Costo", rptArtic.frm). */
class ListadoArticulos extends Informe
{
    public string $codigo = 'cos-listado';
    public string $titulo = 'Listado de artículos (costos)';
    public string $vb = 'Costos\rptArtic.frm';
    public bool $automatico = true;
    public bool $vertical = true;

    public function filtros(): array
    {
        return ['tipo' => ['tipo' => 'select', 'label' => 'Tipo de artículo',
            'opciones' => fn () => DB::table('articulos_tipos')->orderBy('Descripcion')->pluck('Descripcion', 'IdTipo_Articulo')->all()]];
    }

    public function resultado(array $f): Resultado
    {
        $filas = DB::table('articulos as a')->join('articulos_tipos as t', 't.IdTipo_Articulo', '=', 'a.IdTipo_Articulo')
            ->leftJoin('articulos_totales as tt', 'tt.ARTICULO', '=', 'a.CODIGO')
            ->when($f['tipo'], fn ($q, $v) => $q->where('a.IdTipo_Articulo', $v))
            ->orderBy('t.Descripcion')->orderBy('a.IDENTIFICACION')
            ->get(['t.Descripcion as tipo', 'a.IDENTIFICACION as articulo', 'a.DESCRIPCION as descripcion',
                'tt.VALOR_FINAL_BASE as base', 'tt.VALOR_FINAL_ULT as ult']);

        return new Resultado([
            'tipo' => ['label' => 'Tipo'], 'articulo' => ['label' => 'Identificación'], 'descripcion' => ['label' => 'Descripción'],
            'base' => ['label' => 'Valor final base', 'tipo' => 'importe'], 'ult' => ['label' => 'Valor final último', 'tipo' => 'importe'],
        ], $filas, agrupar: 'tipo');
    }
}
