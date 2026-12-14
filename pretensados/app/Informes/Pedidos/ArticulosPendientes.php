<?php

namespace App\Informes\Pedidos;

use App\Informes\Informe;
use App\Informes\Resultado;
use Illuminate\Support\Facades\DB;

/**
 * Artículos pendientes de entrega ("OC Pendientes", ocpdtes.frm). Las variantes de Informes › Entregas pendientes
 * (infartp.frm, agrupado por cliente) y Entregas pendientes por fecha (InfEntM.frm) heredan de esta.
 */
class ArticulosPendientes extends Informe
{
    public string $codigo = 'ped-con-pendientes';
    public string $titulo = 'Artículos pendientes de entrega';
    public string $vb = 'ocpdtes.frm';
    public bool $automatico = true;
    protected string $agruparPor = 'cliente';

    public function filtros(): array
    {
        return ['cliente' => ['tipo' => 'select', 'label' => 'Cliente', 'opciones' => self::clientes()],
            'articulo' => ['tipo' => 'select', 'label' => 'Artículo', 'opciones' => self::articulos()]];
    }

    protected function consulta(array $f)
    {
        return DB::table('oc vtos as v')->join('ordenes compra as o', 'o.NRO-INT', '=', 'v.NRO-OC')
            ->leftJoin('clientes as c', 'c.CODIGO', '=', 'o.CLIENTE')
            ->leftJoin('articulos as a', 'a.CODIGO', '=', 'v.ARTICULO')
            ->leftJoin('ciudades as d', 'd.CODIGO', '=', 'v.DESTINO')
            ->whereColumn('v.CANT-ENT', '<', 'v.CANTIDAD')
            ->when($f['cliente'] ?? null, fn ($q, $v) => $q->where('o.CLIENTE', $v))
            ->when($f['articulo'] ?? null, fn ($q, $v) => $q->where('v.ARTICULO', $v))
            ->when($f['desde'] ?? null, fn ($q, $v) => $q->whereDate('v.FEC-VTO', '>=', $v))
            ->when($f['hasta'] ?? null, fn ($q, $v) => $q->whereDate('v.FEC-VTO', '<=', $v))
            ->selectRaw("c.`RAZON-SOCIAL` cliente, o.NUMERO oc, o.FECHA fecha_oc, v.`FEC-VTO` entrega, a.IDENTIFICACION articulo, d.DESCRIPCION destino,
                v.CANTIDAD pedido, v.`CANT-ENT` entregado, v.CANTIDAD - v.`CANT-ENT` pendiente, v.`IMP-UNIT` precio,
                (v.CANTIDAD - v.`CANT-ENT`) * v.`IMP-UNIT` importe");
    }

    public function resultado(array $f): Resultado
    {
        $q = $this->consulta($f);
        $filas = $this->agruparPor === 'entrega'
            ? $q->orderBy('v.FEC-VTO')->orderBy('c.RAZON-SOCIAL')->get()->map(fn ($r) => (array) $r + ['mes' => $r->entrega ? \Illuminate\Support\Carbon::parse($r->entrega)->translatedFormat('F Y') : 'Sin fecha'])
            : $q->orderBy('c.RAZON-SOCIAL')->orderBy('v.FEC-VTO')->get();

        return new Resultado([
            'mes' => ['label' => 'Mes de entrega', 'oculta' => $this->agruparPor !== 'entrega'],
            'cliente' => ['label' => 'Cliente'], 'oc' => ['label' => 'Pedido'], 'fecha_oc' => ['label' => 'Fecha pedido', 'tipo' => 'fecha'],
            'entrega' => ['label' => 'Entrega', 'tipo' => 'fecha'], 'articulo' => ['label' => 'Artículo'], 'destino' => ['label' => 'Destino'],
            'pedido' => ['label' => 'Pedido', 'tipo' => 'entero'], 'entregado' => ['label' => 'Entregado', 'tipo' => 'entero'],
            'pendiente' => ['label' => 'Pendiente', 'tipo' => 'entero', 'total' => true], 'precio' => ['label' => 'Precio', 'tipo' => 'importe'],
            'importe' => ['label' => 'Importe pendiente', 'tipo' => 'importe', 'total' => true],
        ], $filas, agrupar: $this->agruparPor === 'entrega' ? 'mes' : 'cliente');
    }
}
