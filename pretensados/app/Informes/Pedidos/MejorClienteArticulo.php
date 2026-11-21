<?php

namespace App\Informes\Pedidos;

use App\Informes\Informe;
use App\Informes\Resultado;
use Illuminate\Support\Facades\DB;

/** Mejor cliente por artículo (InfMejxA.frm, "Mejor Clte x Art"): ranking de clientes en cantidad e importe de un artículo. */
class MejorClienteArticulo extends Informe
{
    public string $codigo = 'ped-inf-mejor-cliente-art';
    public string $titulo = 'Mejor cliente por artículo';
    public string $vb = 'InfMejxA.frm';
    public bool $vertical = true;

    public function filtros(): array
    {
        return ['articulo' => ['tipo' => 'select', 'label' => 'Artículo', 'requerido' => true, 'vacio' => 'Elegí un artículo', 'opciones' => self::articulos()]]
            + self::desdeMesActual()
            + ['base' => ['tipo' => 'radio', 'label' => 'Calcular sobre', 'defecto' => 'R', 'requerido' => true, 'opciones' => ['F' => 'Facturas', 'R' => 'Remitos']]];
    }

    public function resultado(array $f): Resultado
    {
        [$d, $h] = self::rango($f);
        $q = $f['base'] === 'F'
            ? DB::table('facturas items as i')->join('facturas as x', fn ($j) => $j->on('x.NRO-INT', '=', 'i.NRO-INT')->on('x.DOC', '=', 'i.DOC'))
                ->selectRaw('x.CLIENTE, SUM(i.CANTIDAD) cantidad, SUM(i.`IMPORTE-NETO`) importe')
            : DB::table('remitos items as i')->join('remitos as x', 'x.NRO-INT', '=', 'i.NRO-REM')
                ->selectRaw('x.CLIENTE, SUM(i.CANTIDAD) cantidad, SUM(i.`IMP-TOTAL`) importe');
        $filas = $q->where('i.ARTICULO', $f['articulo'])->whereBetween(DB::raw('DATE(x.FECHA)'), [$d, $h])
            ->groupBy('x.CLIENTE')->orderByDesc('cantidad')->get();
        $nombres = DB::table('clientes')->whereIn('CODIGO', $filas->pluck('CLIENTE'))->pluck('RAZON-SOCIAL', 'CODIGO');
        $filas = $filas->values()->map(fn ($r, $i) => ['puesto' => $i + 1, 'cliente' => $nombres[$r->CLIENTE] ?? $r->CLIENTE,
            'cantidad' => $r->cantidad, 'importe' => $r->importe, 'barra' => $r->cantidad]);

        return new Resultado([
            'puesto' => ['label' => '#', 'tipo' => 'entero'], 'cliente' => ['label' => 'Cliente'],
            'cantidad' => ['label' => 'Cantidad', 'tipo' => 'cantidad', 'total' => true], 'importe' => ['label' => 'Importe', 'tipo' => 'importe', 'total' => true],
            'barra' => ['label' => '', 'tipo' => 'barra'],
        ], $filas);
    }
}
