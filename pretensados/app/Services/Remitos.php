<?php

namespace App\Services;

use App\Http\Controllers\Pedidos\OrdenCompraController;
use Illuminate\Support\Facades\DB;

/**
 * Efectos de un remito de venta (remitos.frm → Grabar / Command3D3_Click, Devolucion.frm):
 *   - OC VTOS.CANT-ENT += lo entregado de cada renglón de OC (sin pasar lo pedido) → OC ITEMS y estado de la OC
 *   - tipo A (artículo): baja STOCKS (sin quedar negativo), STOCK_ART y STOCK HISTORICO; STOCK_ART_MOV tipo R (cantidad positiva, sentido S)
 *   - tipo M (material): baja STOCK_MP; STOCK_MP_MOV tipo V (IdRem_Vta)
 *   - tipo H (hormigón elaborado): baja los insumos del artículo en STOCK_MP; STOCK_MP_MOV tipo V negativos
 * Al modificar se revierten los efectos anteriores y se vuelven a aplicar (igual que el VB).
 */
class Remitos
{
    /** @param array<int, array{tipo:string, codigo:int, cantidad:float, precio:float, id_oc:?int, nro_oc:?int}> $items */
    public static function aplicar(int $nro, array $items, string $fecha): void
    {
        $fecha = substr($fecha, 0, 10);
        $hoy = now()->toDateString();
        $ocs = [];
        $filas = $movA = $movM = [];
        foreach ($items as $it) {
            $cant = (float) $it['cantidad'];
            $filas[] = ['NRO-REM' => $nro, 'ARTICULO' => $it['tipo'] === 'M' ? 0 : $it['codigo'], 'Material' => $it['tipo'] === 'M' ? $it['codigo'] : 0,
                'CANTIDAD' => $cant, 'NRO-OC' => $it['nro_oc'] ?? 0, 'IMP-UNIT' => $it['precio'], 'IMP-TOTAL' => round($cant * $it['precio'], 2),
                'IdItem_OC' => $it['id_oc'] ?? null, 'Prod_Elaborado' => $it['tipo'] === 'H' ? 'S' : 'N', 'Cant_devuelta' => 0, 'Cant_original' => 0];
        }
        DB::table('remitos items')->insert($filas);

        foreach ($items as $it) {
            $cant = (float) $it['cantidad'];
            if (! empty($it['id_oc'])) {
                $v = DB::table('oc vtos')->where('ID', $it['id_oc'])->first();
                if ($v) {
                    DB::table('oc vtos')->where('ID', $v->ID)->update(['CANT-ENT' => min((int) $v->CANTIDAD, (int) $v->{'CANT-ENT'} + (int) $cant)]);
                    $ocs[$v->{'NRO-OC'}] = true;
                }
            }
            if ($it['tipo'] === 'A') {
                $sto = DB::table('stocks')->where('ARTICULO', $it['codigo'])->first();
                $hay = max(0, (float) ($sto->{'STOCK-ACT'} ?? 0) - $cant);
                if ($sto) DB::table('stocks')->where('ARTICULO', $it['codigo'])->update(['STOCK-ACT' => $hay]);
                Stock::historico($it['codigo'], $hoy, $hay);
                $sa = DB::table('stock_art')->where('ARTICULO', $it['codigo'])->first();
                if ($sa) {
                    DB::table('stock_art')->where('ARTICULO', $it['codigo'])->update(['CANTIDAD' => max(0, (float) $sa->CANTIDAD - $cant), 'FECHA' => max($fecha, substr((string) $sa->FECHA, 0, 10))]);
                }
                $movA[] = ['ARTICULO' => $it['codigo'], 'CANTIDAD' => $cant, 'FECHA' => $fecha, 'REMITO' => $nro, 'LOTE_PROD' => 0, 'TIPO_MOV' => 'R', 'SENTIDO' => 'S'];
            } elseif ($it['tipo'] === 'M') {
                $u = DB::table('materiales')->where('CODIGO', $it['codigo'])->value('IdUnidad');
                Stock::moverMaterial($it['codigo'], $u, -$cant, $fecha, 'V', ['sin_negativo' => true, 'sin_movimiento' => true]);
                $movM[] = ['MATERIAL' => $it['codigo'], 'IDUNIDAD' => $u, 'CANTIDAD' => $cant, 'FECHA' => $fecha, 'REMITO' => 0, 'IdRem_Vta' => $nro, 'IdRem_Obra' => 0, 'LOTE_PROD' => 0, 'TIPO_MOV' => 'V', 'SENTIDO' => 'S'];
            } else {   // H: hormigón elaborado → consume insumos
                foreach (DB::table('articulos_insumos')->where('ARTICULO', $it['codigo'])->get() as $ins) {
                    $usado = (float) $ins->CANTIDAD * $cant;
                    Stock::moverMaterial((int) $ins->MATERIAL, $ins->IDUNIDAD, -$usado, $fecha, 'V', ['sin_negativo' => true, 'sin_movimiento' => true]);
                    $movM[] = ['MATERIAL' => $ins->MATERIAL, 'IDUNIDAD' => $ins->IDUNIDAD, 'CANTIDAD' => -$usado, 'FECHA' => $fecha, 'REMITO' => 0, 'IdRem_Vta' => $nro, 'IdRem_Obra' => 0, 'LOTE_PROD' => 0, 'TIPO_MOV' => 'V', 'SENTIDO' => 'S'];
                }
            }
        }
        if ($movA) DB::table('stock_art_mov')->insert($movA);
        if ($movM) DB::table('stock_mp_mov')->insert($movM);
        foreach (array_keys($ocs) as $oc) OrdenCompraController::totalizar((int) $oc);
    }

    /** Deshace los efectos del remito y borra sus ítems y movimientos (no toca la cabecera). */
    public static function revertir(int $nro): void
    {
        $fecha = (string) DB::table('remitos')->where('NRO-INT', $nro)->value('FECHA');
        $ocs = [];
        foreach (DB::table('remitos items')->where('NRO-REM', $nro)->whereNotNull('IdItem_OC')->get() as $i) {
            $v = DB::table('oc vtos')->where('ID', $i->IdItem_OC)->first();
            if ($v) {
                DB::table('oc vtos')->where('ID', $v->ID)->update(['CANT-ENT' => max(0, (int) $v->{'CANT-ENT'} - (int) $i->CANTIDAD)]);
                $ocs[$v->{'NRO-OC'}] = true;
            }
        }
        // Vuelve al stock la cantidad vigente de cada artículo (lo devuelto ya volvió con la devolución)
        $articulos = DB::table('remitos items')->where('NRO-REM', $nro)->where('ARTICULO', '>', 0)->where('Prod_Elaborado', '!=', 'S')
            ->where('CANTIDAD', '>', 0)->get(['ARTICULO', 'CANTIDAD']);
        foreach ($articulos as $m) {
            $c = (float) $m->CANTIDAD;
            $sto = DB::table('stocks')->where('ARTICULO', $m->ARTICULO)->first();
            if ($sto) {
                DB::table('stocks')->where('ARTICULO', $m->ARTICULO)->update(['STOCK-ACT' => (float) $sto->{'STOCK-ACT'} + $c]);
            } else {
                DB::table('stocks')->insert(['ARTICULO' => $m->ARTICULO, 'STOCK-INI' => $c, 'STOCK-ACT' => $c]);
            }
            Stock::historico((int) $m->ARTICULO, now()->toDateString(), (float) DB::table('stocks')->where('ARTICULO', $m->ARTICULO)->value('STOCK-ACT'));
            DB::table('stock_art')->where('ARTICULO', $m->ARTICULO)->increment('CANTIDAD', $c);
        }
        foreach (DB::table('stock_mp_mov')->where('IdRem_Vta', $nro)->where('TIPO_MOV', 'V')->get() as $m) {
            Stock::moverMaterial((int) $m->MATERIAL, $m->IDUNIDAD, abs((float) $m->CANTIDAD), $fecha ?: now()->toDateString(), 'V', ['sin_movimiento' => true]);
        }
        DB::table('remitos items')->where('NRO-REM', $nro)->delete();
        DB::table('stock_art_mov')->where('REMITO', $nro)->where('TIPO_MOV', 'R')->delete();
        DB::table('stock_mp_mov')->where('IdRem_Vta', $nro)->where('TIPO_MOV', 'V')->delete();
        foreach (array_keys($ocs) as $oc) OrdenCompraController::totalizar((int) $oc);
    }

    /** "Entregas Pdtes": renglones de OC de un cliente con saldo a entregar. */
    public static function pendientes(int $cliente)
    {
        return DB::table('oc vtos as v')->join('ordenes compra as o', 'o.NRO-INT', '=', 'v.NRO-OC')
            ->leftJoin('articulos as a', 'a.CODIGO', '=', 'v.ARTICULO')
            ->leftJoin('ciudades as c', 'c.CODIGO', '=', 'v.DESTINO')
            ->where('o.CLIENTE', $cliente)->whereColumn('v.CANT-ENT', '<', 'v.CANTIDAD')
            ->orderBy('v.FEC-VTO')->orderBy('o.NRO-INT')
            ->get(['v.ID', 'v.NRO-OC', 'o.NUMERO', 'v.ARTICULO', 'a.IDENTIFICACION', 'a.Prod_Elaborado', 'c.DESCRIPCION as DESTINO', 'v.FEC-VTO',
                'v.CANTIDAD', 'v.CANT-ENT', 'v.IMP-UNIT', DB::raw('v.CANTIDAD - v.`CANT-ENT` as PDTE')]);
    }
}
