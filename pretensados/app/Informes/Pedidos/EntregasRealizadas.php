<?php

namespace App\Informes\Pedidos;

use App\Informes\Informe;
use App\Informes\Resultado;
use Illuminate\Support\Facades\DB;

/** Informes › Entregas realizadas (InfEnt.frm): artículos entregados con remito en un período. */
class EntregasRealizadas extends Informe
{
    public string $codigo = 'ped-inf-entregas';
    public string $titulo = 'Entregas realizadas';
    public string $vb = 'InfEnt.frm';

    public function filtros(): array
    {
        return self::desdeMesActual() + ['cliente' => ['tipo' => 'select', 'label' => 'Cliente', 'opciones' => self::clientes()]];
    }

    public function resultado(array $f): Resultado
    {
        [$d, $h] = self::rango($f);
        $filas = DB::table('remitos items as i')->join('remitos as r', 'r.NRO-INT', '=', 'i.NRO-REM')
            ->leftJoin('clientes as c', 'c.CODIGO', '=', 'r.CLIENTE')
            ->leftJoin('articulos as a', 'a.CODIGO', '=', 'i.ARTICULO')->leftJoin('materiales as m', 'm.CODIGO', '=', 'i.Material')
            ->leftJoin('ordenes compra as o', 'o.NRO-INT', '=', 'i.NRO-OC')
            ->whereBetween(DB::raw('DATE(r.FECHA)'), [$d, $h])
            ->when($f['cliente'], fn ($q, $v) => $q->where('r.CLIENTE', $v))
            ->orderBy('c.RAZON-SOCIAL')->orderBy('r.FECHA')
            ->selectRaw('c.`RAZON-SOCIAL` cliente, r.FECHA fecha, COALESCE(NULLIF(r.NUMERO, 0), r.`NRO-INT`) remito, o.NUMERO oc,
                COALESCE(a.IDENTIFICACION, m.DESCRIPCION) articulo, i.CANTIDAD cantidad, i.`IMP-UNIT` precio, i.`IMP-TOTAL` importe')
            ->get();

        return new Resultado([
            'cliente' => ['label' => 'Cliente'], 'fecha' => ['label' => 'Fecha', 'tipo' => 'fecha'], 'remito' => ['label' => 'Remito'], 'oc' => ['label' => 'Pedido'],
            'articulo' => ['label' => 'Artículo'], 'cantidad' => ['label' => 'Cantidad', 'tipo' => 'cantidad', 'total' => true],
            'precio' => ['label' => 'Precio', 'tipo' => 'importe'], 'importe' => ['label' => 'Importe', 'tipo' => 'importe', 'total' => true],
        ], $filas, agrupar: 'cliente');
    }
}
