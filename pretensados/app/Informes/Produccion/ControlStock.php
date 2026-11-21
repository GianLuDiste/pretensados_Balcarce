<?php

namespace App\Informes\Produccion;

use App\Informes\Informe;
use App\Informes\Resultado;
use Illuminate\Support\Facades\DB;

/** Control de stock (CStock.frm): planilla de artículos por tipo para el recuento físico, con el stock del sistema. */
class ControlStock extends Informe
{
    public string $codigo = 'pro-inf-control-stock';
    public string $titulo = 'Control de stock';
    public string $vb = 'CStock.frm';
    public bool $vertical = true;
    public ?string $ayuda = 'Planilla para recontar la playa: imprimila y anotá lo contado en la última columna.';

    public function filtros(): array
    {
        return [
            'tipo' => ['tipo' => 'select', 'label' => 'Tipo de artículo',
                'opciones' => fn () => DB::table('tipos de articulo')->orderBy('DESCRIPCION')->pluck('DESCRIPCION', 'CODIGO')->all()],
            'con_stock' => ['tipo' => 'check', 'label' => 'Mostrar el stock del sistema'],
        ];
    }

    public function resultado(array $f): Resultado
    {
        $filas = DB::table('articulos as a')->leftJoin('tipos de articulo as t', 't.CODIGO', '=', 'a.TIPO')
            ->leftJoin('stocks as s', 's.ARTICULO', '=', 'a.CODIGO')
            ->when($f['tipo'], fn ($q, $v) => $q->where('a.TIPO', $v))
            ->orderBy('t.DESCRIPCION')->orderBy('a.IDENTIFICACION')
            ->get(['t.DESCRIPCION as tipo', 'a.IDENTIFICACION as articulo', 'a.DESCRIPCION as descripcion', 's.STOCK-ACT as stock'])
            ->map(fn ($r) => (array) $r + ['contado' => '']);

        $cols = ['tipo' => ['label' => 'Tipo'], 'articulo' => ['label' => 'Identificación'], 'descripcion' => ['label' => 'Descripción']];
        if ($f['con_stock']) $cols['stock'] = ['label' => 'Stock sistema', 'tipo' => 'cantidad'];
        $cols['contado'] = ['label' => 'Cantidad contada'];

        return new Resultado($cols, $filas, agrupar: 'tipo');
    }
}
