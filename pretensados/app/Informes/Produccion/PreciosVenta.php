<?php

namespace App\Informes\Produccion;

use App\Informes\Informe;
use App\Informes\Resultado;
use App\Services\Stock;
use Illuminate\Support\Facades\DB;

/** Lista de precios de venta: costo de una lista + un porcentaje de recargo (PciosVta.frm). */
class PreciosVenta extends Informe
{
    public string $codigo = 'pro-inf-precios';
    public string $titulo = 'Precios de venta';
    public string $vb = 'PciosVta.frm';
    public bool $vertical = true;

    public function filtros(): array
    {
        return [
            'lista' => ['tipo' => 'select', 'label' => 'Lista de costos', 'requerido' => true, 'defecto' => fn () => Stock::listaActiva(),
                'opciones' => fn () => DB::table('costos')->orderByDesc('CODIGO')->pluck('DESCRIPCION', 'CODIGO')->all()],
            'porcentaje' => ['tipo' => 'texto', 'label' => '% de recargo sobre el costo', 'requerido' => true, 'defecto' => '0'],
        ];
    }

    public function reglas(): array
    {
        return ['porcentaje' => ['required', 'numeric']] + parent::reglas();
    }

    public function resultado(array $f): Resultado
    {
        $pct = (float) str_replace(',', '.', (string) $f['porcentaje']);
        $costos = DB::table('costos items')->where('LISTA', $f['lista'])->pluck('COSTO', 'ARTICULO');
        $filas = DB::table('articulos')->orderBy('IDENTIFICACION')->get(['CODIGO', 'IDENTIFICACION', 'DESCRIPCION'])
            ->map(fn ($a) => [
                'codigo' => $a->CODIGO, 'articulo' => $a->IDENTIFICACION, 'descripcion' => $a->DESCRIPCION,
                'costo' => (float) ($costos[$a->CODIGO] ?? 0),
                'precio' => (float) ($costos[$a->CODIGO] ?? 0) * (1 + $pct / 100),
            ]);

        return new Resultado([
            'codigo' => ['label' => 'Código', 'tipo' => 'entero'], 'articulo' => ['label' => 'Identificación'],
            'descripcion' => ['label' => 'Descripción'], 'costo' => ['label' => 'Costo', 'tipo' => 'importe'],
            'precio' => ['label' => 'Precio de venta', 'tipo' => 'importe'],
        ], $filas, resumen: ['Recargo' => number_format($pct, 2, ',', '.') . ' %']);
    }
}
