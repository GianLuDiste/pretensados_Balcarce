<?php

namespace App\Support;

use Illuminate\Support\Facades\DB;

/**
 * Estado de las órdenes de compra a proveedores (OC.IdStatus).
 * Los códigos 1 (emitida), 2 (entregada) y 0 (anulada) vienen del VB y se conservan; 6 es nuevo.
 * Pendiente → (Ingreso de materia prima) → Recibida Parcial / Recibida Total. Anulada solo desde Pendiente sin ingresos.
 */
class EstadoOc
{
    public const PENDIENTE        = 1;
    public const RECIBIDA_PARCIAL = 6;
    public const RECIBIDA_TOTAL   = 2;
    public const ANULADA          = 0;

    public const NOMBRES = [
        self::PENDIENTE => 'Pendiente', self::RECIBIDA_PARCIAL => 'Recibida Parcial',
        self::RECIBIDA_TOTAL => 'Recibida Total', self::ANULADA => 'Anulada',
    ];

    /** Estados que solo pueden venir de OC grabadas con el sistema anterior. */
    private const DEL_VB = [3 => 'Rechazada', 4 => 'Facturada parcialmente', 5 => 'Facturada'];

    private const CLASES = [self::PENDIENTE => 'est-pd', self::RECIBIDA_PARCIAL => 'est-ap', self::RECIBIDA_TOTAL => 'est-at', self::ANULADA => 'est-na'];

    public static function nombre(mixed $codigo): string
    {
        $c = $codigo === null ? self::PENDIENTE : (int) $codigo;

        return self::NOMBRES[$c] ?? self::DEL_VB[$c] ?? "Estado {$c}";
    }

    public static function clase(mixed $codigo): string
    {
        return self::CLASES[$codigo === null ? self::PENDIENTE : (int) $codigo] ?? '';
    }

    /** ¿Se le puede generar un ingreso de materia prima? */
    public static function recibible(mixed $codigo): bool
    {
        return in_array($codigo === null ? self::PENDIENTE : (int) $codigo, [self::PENDIENTE, self::RECIBIDA_PARCIAL], true);
    }

    /** Ingresos de materia prima (remitos de proveedor) generados desde la OC. */
    public static function ingresos(int $idOc)
    {
        return DB::table('remitos prv')->where('IdOC', $idOc)->orderBy('NRO-INT')->get(['NRO-INT', 'NUMERO', 'FECHA']);
    }

    /** Cantidad recibida de cada renglón de la OC (Nro_Renglon => cantidad), sin contar el ingreso $excepto. */
    public static function recibidoPorRenglon(int $idOc, ?int $excepto = null): array
    {
        return DB::table('remitos prv items as i')->join('remitos prv as r', 'r.NRO-INT', '=', 'i.NRO-REM')
            ->where('r.IdOC', $idOc)->whereNotNull('i.Nro_Renglon_OC')
            ->when($excepto, fn ($q, $nro) => $q->where('r.NRO-INT', '!=', $nro))
            ->groupBy('i.Nro_Renglon_OC')
            ->selectRaw('i.Nro_Renglon_OC as renglon, SUM(i.Cant_Recibida) as recibido')
            ->pluck('recibido', 'renglon')->map(fn ($v) => (float) $v)->all();
    }

    /**
     * Recalcula el estado según lo recibido en todos sus ingresos: nada → Pendiente; cada renglón con lo pedido
     * (o más) → Recibida Total; si no → Recibida Parcial. Una OC anulada o con un estado del VB no se toca.
     */
    public static function recalcular(int $idOc): void
    {
        $actual = DB::table('oc')->where('IdOC', $idOc)->value('IdStatus');
        if (! in_array($actual === null ? self::PENDIENTE : (int) $actual, [self::PENDIENTE, self::RECIBIDA_PARCIAL, self::RECIBIDA_TOTAL], true)) {
            return;
        }

        $recibido = self::recibidoPorRenglon($idOc);
        $pedido = DB::table('oc_items')->where('IdOC', $idOc)->pluck('Cantidad', 'Nro_Renglon');

        if (array_sum($recibido) <= 0) {
            $nuevo = self::PENDIENTE;
        } else {
            $completa = $pedido->every(fn ($cant, $renglon) => ($recibido[$renglon] ?? 0) + 0.00001 >= (float) $cant);
            $nuevo = $completa ? self::RECIBIDA_TOTAL : self::RECIBIDA_PARCIAL;
        }

        DB::table('oc')->where('IdOC', $idOc)->update(['IdStatus' => $nuevo]);
    }
}
