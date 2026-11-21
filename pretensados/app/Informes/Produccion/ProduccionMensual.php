<?php

namespace App\Informes\Produccion;

use App\Informes\Informe;
use App\Informes\Resultado;
use Illuminate\Support\Facades\DB;

/** Detalle mensual de producción por artículo, turno y día (InfPMes.frm). */
class ProduccionMensual extends Informe
{
    public string $codigo = 'pro-inf-produccion';
    public string $titulo = 'Producción mensual';
    public string $vb = 'InfPMes.frm';
    public ?string $ayuda = 'Cantidades producidas por día (columnas 1 a 31) y turno de cada artículo, con el total del mes.';

    public function filtros(): array
    {
        return self::mesActual('Período');
    }

    public function resultado(array $f): Resultado
    {
        [$desde, $hasta] = self::rangoMes($f['mes']);
        $prod = DB::table('produccion diaria as p')->join('articulos as a', 'a.CODIGO', '=', 'p.ARTICULO')
            ->whereBetween(DB::raw('DATE(p.FECHA)'), [$desde, $hasta])
            ->orderBy('a.IDENTIFICACION')
            ->get(['a.IDENTIFICACION', 'a.DESCRIPCION', 'p.FECHA', 'p.CANT-T1', 'p.CANT-T2', 'p.CANT-T3', 'p.CANT-T4']);

        $filas = [];
        $turnos = [1 => 0, 2 => 0, 3 => 0, 4 => 0];
        foreach ($prod->groupBy('IDENTIFICACION') as $iden => $dias) {
            $art = "{$iden} — {$dias->first()->DESCRIPCION}";
            for ($t = 1; $t <= 4; $t++) {
                $fila = ['articulo' => $art, 'turno' => "{$t}º turno", 'total' => 0];
                foreach ($dias as $d) {
                    $c = (int) $d->{"CANT-T{$t}"};
                    $dia = (int) substr($d->FECHA, 8, 2);
                    $fila["d{$dia}"] = ($fila["d{$dia}"] ?? 0) + $c ?: null;
                    $fila['total'] += $c;
                }
                $turnos[$t] += $fila['total'];
                if ($fila['total'] > 0) $filas[] = $fila;
            }
        }

        $cols = ['articulo' => ['label' => 'Artículo'], 'turno' => ['label' => 'Turno']];
        for ($d = 1; $d <= (int) substr($hasta, 8, 2); $d++) {
            $cols["d{$d}"] = ['label' => (string) $d, 'tipo' => 'entero'];
        }
        $cols['total'] = ['label' => 'Total', 'tipo' => 'entero', 'total' => true];

        return new Resultado($cols, $filas, agrupar: 'articulo', resumen: [
            '1º turno' => $turnos[1], '2º turno' => $turnos[2], '3º turno' => $turnos[3], '4º turno' => $turnos[4],
            'Total del mes' => array_sum($turnos),
        ]);
    }
}
