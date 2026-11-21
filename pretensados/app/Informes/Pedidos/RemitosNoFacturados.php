<?php

namespace App\Informes\Pedidos;

use App\Informes\Informe;
use App\Informes\Resultado;
use Illuminate\Support\Facades\DB;

/** Consultas › Remitos no facturados ("Remitos Pendientes", RemPdtes.frm): estado P y facturables. */
class RemitosNoFacturados extends Informe
{
    public string $codigo = 'ped-con-rem-no-fact';
    public string $titulo = 'Remitos no facturados';
    public string $vb = 'RemPdtes.frm';
    public bool $automatico = true;

    public function filtros(): array
    {
        return ['cliente' => ['tipo' => 'select', 'label' => 'Cliente', 'opciones' => self::clientes()]];
    }

    public function resultado(array $f): Resultado
    {
        $filas = DB::table('remitos as r')->leftJoin('clientes as c', 'c.CODIGO', '=', 'r.CLIENTE')
            ->where('r.ESTADO', 'P')->where(fn ($q) => $q->whereNull('r.NO-FACTURAR')->orWhere('r.NO-FACTURAR', '!=', 'V'))
            ->when($f['cliente'], fn ($q, $v) => $q->where('r.CLIENTE', $v))
            ->orderBy('c.RAZON-SOCIAL')->orderBy('r.FECHA')
            ->get(['c.RAZON-SOCIAL as cliente', 'r.FECHA as fecha', 'r.NUMERO as remito', 'r.NRO-INT as interno', 'r.IMP-TOTAL as importe']);

        return new Resultado([
            'cliente' => ['label' => 'Cliente'], 'fecha' => ['label' => 'Fecha', 'tipo' => 'fecha'], 'remito' => ['label' => 'Remito'],
            'interno' => ['label' => 'Nº interno'], 'importe' => ['label' => 'Importe', 'tipo' => 'importe', 'total' => true],
        ], $filas, agrupar: 'cliente', resumen: ['Remitos' => $filas->count()]);
    }
}
