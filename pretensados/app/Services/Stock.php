<?php

namespace App\Services;

use Illuminate\Support\Facades\DB;

/**
 * Movimientos de stock de artículos y de materias primas, tal como los grababa el VB:
 *
 * Artículos (Stocks.frm, MovStock.frm, prodia.frm, remitos.frm):
 *   STOCKS (STOCK-INI / STOCK-ACT), STOCK HISTORICO (stock del artículo al cierre de una fecha),
 *   STOCK AJUSTES (ajustes manuales), STOCK_ART (cantidad actual) y STOCK_ART_MOV (cada movimiento).
 * Materias primas (StockMP.frm, RemProv.frm, prodia.frm):
 *   STOCK_MP (cantidad actual) y STOCK_MP_MOV (cada movimiento).
 *
 * Tipos de movimiento: ver tablas motivos_stock / motivos_stock_mp (A ajuste, P producción, R remito, ...).
 * Las tablas son MyISAM (sin transacciones): cada método escribe en orden y sin pasos que puedan fallar a mitad.
 */
class Stock
{
    /** Lista de costos activa (gListaC del VB). */
    public static function listaActiva(): int
    {
        return (int) DB::table('costos')->where('ACTIVA', 'S')->value('CODIGO');
    }

    public static function stockArticulo(int $art): float
    {
        return (float) DB::table('stocks')->where('ARTICULO', $art)->value('STOCK-ACT');
    }

    /**
     * Movimiento de un artículo (MovStock.Grabar del VB).
     * $cant con signo: + ingreso, - egreso.
     * $o: remito, lote, turno, costo, obs, rem_obra, ajuste (bool: registra en STOCK AJUSTES),
     *     fecha_historico (por defecto la del movimiento), sin_negativo (bool: el stock no baja de 0, como prodia.frm)
     */
    public static function moverArticulo(int $art, float $cant, string $fecha, string $tipo, array $o = []): float
    {
        $fecha = substr($fecha, 0, 10);
        $sto = DB::table('stocks')->where('ARTICULO', $art)->first();
        if (! $sto) {
            $hay = max(0, $cant);
            DB::table('stocks')->insert(['ARTICULO' => $art, 'STOCK-INI' => $hay, 'STOCK-ACT' => $hay]);
        } else {
            $hay = (float) $sto->{'STOCK-ACT'} + $cant;
            if (! empty($o['sin_negativo']) && $hay < 0) $hay = 0;
            DB::table('stocks')->where('ARTICULO', $art)->update(['STOCK-ACT' => $hay]);
        }

        self::historico($art, $o['fecha_historico'] ?? $fecha, $hay);

        if ($cant != 0) {
            if (! empty($o['ajuste'])) {
                DB::table('stock ajustes')->insert(['FECHA' => $fecha, 'ARTICULO' => $art, 'LISTA' => self::listaActiva(),
                    'AJUSTE' => (int) round($cant), 'Observaciones' => $o['obs'] ?? null]);
            }
            self::stockArt($art, $cant, $fecha);
            DB::table('stock_art_mov')->insert([
                'ARTICULO' => $art, 'CANTIDAD' => $cant, 'FECHA' => $fecha,
                'REMITO' => $o['remito'] ?? 0, 'LOTE_PROD' => $o['lote'] ?? null, 'TIPO_MOV' => $tipo,
                'SENTIDO' => $cant < 0 ? 'S' : 'E', 'IdRem_Obra' => $o['rem_obra'] ?? null,
                'Turno' => $o['turno'] ?? null, 'Costo' => $o['costo'] ?? null, 'Observaciones' => $o['obs'] ?? null,
            ]);
        }

        return $hay;
    }

    /**
     * Ajuste de stock a un valor contado (Stocks.Command3D1_Click del VB): fija STOCK-INI y STOCK-ACT
     * y registra la diferencia como ajuste (tipo A).
     */
    public static function fijarArticulo(int $art, float $ini, float $actualAnterior, float $nuevo, string $fecha, ?string $obs): void
    {
        $fecha = substr($fecha, 0, 10);
        if (DB::table('stocks')->where('ARTICULO', $art)->exists()) {
            DB::table('stocks')->where('ARTICULO', $art)->update(['STOCK-INI' => $ini, 'STOCK-ACT' => $nuevo]);
        } else {
            DB::table('stocks')->insert(['ARTICULO' => $art, 'STOCK-INI' => $ini, 'STOCK-ACT' => $nuevo]);
        }
        self::historico($art, $fecha, $nuevo);

        $aj = $nuevo - $actualAnterior;
        if ($aj != 0) {
            DB::table('stock ajustes')->insert(['FECHA' => $fecha, 'ARTICULO' => $art, 'LISTA' => self::listaActiva(),
                'AJUSTE' => (int) round($aj), 'Observaciones' => $obs]);
            // Stock_Art queda con la cantidad contada
            $sa = DB::table('stock_art')->where('ARTICULO', $art)->first();
            if (! $sa) {
                DB::table('stock_art')->insert(['ARTICULO' => $art, 'CANTIDAD' => $nuevo, 'FECHA' => $fecha]);
            } else {
                DB::table('stock_art')->where('ARTICULO', $art)->update(['CANTIDAD' => $nuevo, 'FECHA' => max($fecha, substr((string) $sa->FECHA, 0, 10))]);
            }
            DB::table('stock_art_mov')->insert(['ARTICULO' => $art, 'CANTIDAD' => $aj, 'FECHA' => $fecha,
                'TIPO_MOV' => 'A', 'SENTIDO' => $aj < 0 ? 'S' : 'E', 'Observaciones' => $obs]);
        }
    }

    /** STOCK HISTORICO: una fila por fecha y artículo con el stock resultante. */
    public static function historico(int $art, string $fecha, float $hay): void
    {
        $q = DB::table('stock historico')->whereDate('FECHA', $fecha)->where('ARTICULO', $art);
        if ($q->exists()) {
            $q->update(['STOCK' => (int) round($hay)]);
        } else {
            DB::table('stock historico')->insert(['FECHA' => $fecha, 'ARTICULO' => $art, 'LISTA' => self::listaActiva(), 'STOCK' => (int) round($hay)]);
        }
    }

    private static function stockArt(int $art, float $cant, string $fecha): void
    {
        $sa = DB::table('stock_art')->where('ARTICULO', $art)->first();
        if (! $sa) {
            DB::table('stock_art')->insert(['ARTICULO' => $art, 'CANTIDAD' => max(0, $cant), 'FECHA' => $fecha]);
        } else {
            DB::table('stock_art')->where('ARTICULO', $art)->update([
                'CANTIDAD' => (float) $sa->CANTIDAD + $cant,
                'FECHA'    => max($fecha, substr((string) $sa->FECHA, 0, 10)),
            ]);
        }
    }

    // ------------------------------------------------------------------ materias primas

    public static function stockMaterial(int $mat): float
    {
        return (float) DB::table('stock_mp')->where('MATERIAL', $mat)->value('CANTIDAD');
    }

    /**
     * Movimiento de una materia prima. $cant con signo.
     * $o: remito, lote, rem_obra, rem_vta, obs, sin_negativo (bool), sin_movimiento (bool: solo actualiza STOCK_MP)
     */
    public static function moverMaterial(int $mat, ?string $unidad, float $cant, string $fecha, string $tipo, array $o = []): void
    {
        $fecha = substr($fecha, 0, 10);
        $s = DB::table('stock_mp')->where('MATERIAL', $mat)->first();
        if (! $s) {
            DB::table('stock_mp')->insert(['MATERIAL' => $mat, 'IDUNIDAD' => $unidad, 'CANTIDAD' => max(0, $cant), 'FECHA' => $fecha]);
        } else {
            $nueva = (float) $s->CANTIDAD + $cant;
            if (! empty($o['sin_negativo']) && $nueva < 0) $nueva = 0;
            DB::table('stock_mp')->where('MATERIAL', $mat)->update([
                'CANTIDAD' => $nueva,
                'FECHA'    => max($fecha, substr((string) $s->FECHA, 0, 10)),
            ]);
        }
        if (empty($o['sin_movimiento']) && $cant != 0) {
            DB::table('stock_mp_mov')->insert([
                'MATERIAL' => $mat, 'IDUNIDAD' => $unidad, 'CANTIDAD' => $cant, 'FECHA' => $fecha,
                'REMITO' => $o['remito'] ?? null, 'LOTE_PROD' => $o['lote'] ?? null, 'TIPO_MOV' => $tipo,
                'SENTIDO' => $cant < 0 ? 'S' : 'E', 'IdRem_Obra' => $o['rem_obra'] ?? null, 'IdRem_Vta' => $o['rem_vta'] ?? null,
                'Observaciones' => $o['obs'] ?? null,
            ]);
        }
    }

    /** Ajuste de materia prima a una cantidad contada (StockMP.Command3D1_Click). */
    public static function fijarMaterial(int $mat, ?string $unidad, float $anterior, float $nueva, string $fecha, ?string $obs): void
    {
        $aj = $nueva - $anterior;
        if ($aj == 0) return;
        $fecha = substr($fecha, 0, 10);
        $s = DB::table('stock_mp')->where('MATERIAL', $mat)->first();
        if (! $s) {
            DB::table('stock_mp')->insert(['MATERIAL' => $mat, 'IDUNIDAD' => $unidad, 'CANTIDAD' => $nueva, 'FECHA' => $fecha]);
        } else {
            DB::table('stock_mp')->where('MATERIAL', $mat)->update(['CANTIDAD' => $nueva, 'FECHA' => max($fecha, substr((string) $s->FECHA, 0, 10))]);
        }
        DB::table('stock_mp_mov')->insert(['MATERIAL' => $mat, 'IDUNIDAD' => $unidad, 'CANTIDAD' => $aj, 'FECHA' => $fecha,
            'TIPO_MOV' => 'A', 'SENTIDO' => $aj > 0 ? 'E' : 'S', 'Observaciones' => $obs]);
    }
}
