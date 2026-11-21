<?php

namespace App\Support;

/** Importe en letras para órdenes de compra, recibos y órdenes de pago (reemplaza Numb2Words.dll del VB). */
class NumeroALetras
{
    private const UNIDADES = ['', 'UN', 'DOS', 'TRES', 'CUATRO', 'CINCO', 'SEIS', 'SIETE', 'OCHO', 'NUEVE', 'DIEZ',
        'ONCE', 'DOCE', 'TRECE', 'CATORCE', 'QUINCE', 'DIECISÉIS', 'DIECISIETE', 'DIECIOCHO', 'DIECINUEVE', 'VEINTE',
        'VEINTIÚN', 'VEINTIDÓS', 'VEINTITRÉS', 'VEINTICUATRO', 'VEINTICINCO', 'VEINTISÉIS', 'VEINTISIETE', 'VEINTIOCHO', 'VEINTINUEVE'];
    private const DECENAS = ['', '', '', 'TREINTA', 'CUARENTA', 'CINCUENTA', 'SESENTA', 'SETENTA', 'OCHENTA', 'NOVENTA'];
    private const CENTENAS = ['', 'CIENTO', 'DOSCIENTOS', 'TRESCIENTOS', 'CUATROCIENTOS', 'QUINIENTOS', 'SEISCIENTOS', 'SETECIENTOS', 'OCHOCIENTOS', 'NOVECIENTOS'];

    /** 1234.5 → "PESOS UN MIL DOSCIENTOS TREINTA Y CUATRO CON 50/100" */
    public static function pesos(float $importe): string
    {
        $importe = round(abs($importe), 2);
        $entero = (int) floor($importe);
        $cent = (int) round(($importe - $entero) * 100);

        return 'PESOS ' . ($entero === 0 ? 'CERO' : self::numero($entero)) . sprintf(' CON %02d/100', $cent);
    }

    public static function numero(int $n): string
    {
        if ($n >= 1000000) {
            $m = intdiv($n, 1000000);
            $r = $n % 1000000;
            return trim(($m === 1 ? 'UN MILLÓN' : self::numero($m) . ' MILLONES') . ($r ? ' ' . self::numero($r) : ''));
        }
        if ($n >= 1000) {
            $m = intdiv($n, 1000);
            $r = $n % 1000;
            return trim(($m === 1 ? 'UN MIL' : self::numero($m) . ' MIL') . ($r ? ' ' . self::numero($r) : ''));
        }
        if ($n >= 100) {
            if ($n === 100) return 'CIEN';
            $r = $n % 100;
            return trim(self::CENTENAS[intdiv($n, 100)] . ($r ? ' ' . self::numero($r) : ''));
        }
        if ($n < 30) return self::UNIDADES[$n];
        $u = $n % 10;

        return self::DECENAS[intdiv($n, 10)] . ($u ? ' Y ' . self::UNIDADES[$u] : '');
    }
}
