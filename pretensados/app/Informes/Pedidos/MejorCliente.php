<?php

namespace App\Informes\Pedidos;

use App\Informes\Informe;
use App\Informes\Resultado;
use Illuminate\Support\Facades\DB;

/**
 * Mejor cliente (InfMejor.frm, "Mejor Cliente"): ranking de clientes por importe neto facturado en el período.
 * Además de facturas (como el VB) permite calcularlo por remitos, ya que la facturación del sistema anterior se dejó de usar en 2012.
 */
class MejorCliente extends Informe
{
    public string $codigo = 'ped-inf-mejor-cliente';
    public string $titulo = 'Mejor cliente';
    public string $vb = 'InfMejor.frm';
    public bool $vertical = true;

    public function filtros(): array
    {
        return self::desdeMesActual() + ['base' => ['tipo' => 'radio', 'label' => 'Calcular sobre', 'defecto' => 'R', 'requerido' => true,
            'opciones' => ['F' => 'Facturas (neto)', 'R' => 'Remitos']]];
    }

    public function resultado(array $f): Resultado
    {
        [$d, $h] = self::rango($f);
        $q = $f['base'] === 'F'
            ? DB::table('facturas as x')->whereIn('x.DOC', ['FA', 'ND'])->where(fn ($w) => $w->whereNull('x.ESTADO')->orWhere('x.ESTADO', '!=', 'A'))
                ->selectRaw('x.CLIENTE, SUM(x.`IMPORTE-NETO`) importe, COUNT(*) cant')
            : DB::table('remitos as x')->selectRaw('x.CLIENTE, SUM(x.`IMP-TOTAL`) importe, COUNT(*) cant');
        $filas = $q->whereBetween(DB::raw('DATE(x.FECHA)'), [$d, $h])->groupBy('x.CLIENTE')->orderByDesc('importe')->get();
        $nombres = DB::table('clientes')->whereIn('CODIGO', $filas->pluck('CLIENTE'))->pluck('RAZON-SOCIAL', 'CODIGO');
        $total = $filas->sum('importe') ?: 1;
        $filas = $filas->values()->map(fn ($r, $i) => ['puesto' => $i + 1, 'cliente' => $nombres[$r->CLIENTE] ?? $r->CLIENTE, 'cant' => $r->cant,
            'importe' => $r->importe, 'porc' => 100 * $r->importe / $total, 'barra' => $r->importe]);

        return new Resultado([
            'puesto' => ['label' => '#', 'tipo' => 'entero'], 'cliente' => ['label' => 'Cliente'],
            'cant' => ['label' => $f['base'] === 'F' ? 'Comprobantes' : 'Remitos', 'tipo' => 'entero', 'total' => true],
            'importe' => ['label' => 'Importe', 'tipo' => 'importe', 'total' => true], 'porc' => ['label' => '%', 'tipo' => 'porc'],
            'barra' => ['label' => '', 'tipo' => 'barra'],
        ], $filas);
    }
}
