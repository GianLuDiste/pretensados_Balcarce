<?php

namespace App\Informes\Produccion;

use App\Informes\Informe;
use App\Informes\Resultado;
use Illuminate\Support\Facades\DB;

/** Lista de artículos (menú Producción › Informes, reporte Crystal listart.rpt). */
class ListaArticulos extends Informe
{
    public string $codigo = 'pro-inf-articulos';
    public string $titulo = 'Lista de artículos';
    public string $vb = 'listart.rpt (Princ.lart_Click)';
    public bool $automatico = true;
    public bool $vertical = true;

    public function filtros(): array
    {
        return ['tipo' => ['tipo' => 'select', 'label' => 'Tipo de artículo',
            'opciones' => fn () => DB::table('tipos de articulo')->orderBy('DESCRIPCION')->pluck('DESCRIPCION', 'CODIGO')->all()]];
    }

    public function resultado(array $f): Resultado
    {
        $filas = DB::table('articulos as a')->leftJoin('tipos de articulo as t', 't.CODIGO', '=', 'a.TIPO')
            ->when($f['tipo'], fn ($q, $v) => $q->where('a.TIPO', $v))
            ->orderBy('t.DESCRIPCION')->orderBy('a.IDENTIFICACION')
            ->get(['t.DESCRIPCION as tipo', 'a.CODIGO as codigo', 'a.IDENTIFICACION as identificacion', 'a.DESCRIPCION as descripcion', 'a.COSTO as costo']);

        return new Resultado([
            'tipo' => ['label' => 'Tipo'], 'codigo' => ['label' => 'Código', 'tipo' => 'entero'],
            'identificacion' => ['label' => 'Identificación'], 'descripcion' => ['label' => 'Descripción'],
            'costo' => ['label' => 'Costo (lista activa)', 'tipo' => 'importe'],
        ], $filas, agrupar: 'tipo', resumen: ['Artículos' => $filas->count()]);
    }
}
