<?php

namespace App\Informes\Personal;

use App\Informes\Informe;
use App\Informes\Resultado;
use Illuminate\Support\Facades\DB;

/** Planilla mensual de asistencia: empleados × días (InfAMes.frm, "Lista Empleados x Fecha Baja"). */
class AsistenciaMensual extends Informe
{
    public string $codigo = 'per-inf-asist-mes';
    public string $titulo = 'Asistencia mensual';
    public string $vb = 'InfAMes.frm';

    public function filtros(): array
    {
        return self::mesActual('Período');
    }

    public function resultado(array $f): Resultado
    {
        [$d, $h] = self::rango(['desde' => self::rangoMes($f['mes'])[0], 'hasta' => self::rangoMes($f['mes'])[1]]);
        // Empleados activos al comienzo del mes (sin baja, o con egreso posterior)
        $emps = DB::table('empleados')->where(fn ($q) => $q->whereNull('BAJA')->orWhere('BAJA', '!=', 'S')->orWhereDate('FEC-EGRESO', '>=', $d))
            ->orderBy('TURNO')->orderBy('DESCRIPCION')->get(['CODIGO', 'DESCRIPCION', 'TURNO']);
        $asis = DB::table('asistencias')->whereBetween(DB::raw('DATE(FECHA)'), [$d, $h])->get()
            ->groupBy('EMPLEADO')->map(fn ($g) => $g->mapWithKeys(fn ($a) => [(int) substr($a->FECHA, 8, 2) => $a->ASIST]));
        $dias = (int) substr($h, 8, 2);

        $filas = $emps->map(function ($e) use ($asis, $dias) {
            $fila = ['turno' => $e->TURNO, 'empleado' => $e->DESCRIPCION, 'p' => 0];
            for ($i = 1; $i <= $dias; $i++) {
                $v = $asis[$e->CODIGO][$i] ?? null;
                $fila["d$i"] = $v;
                if ($v === 'P') $fila['p']++;
            }
            return $fila;
        });

        $cols = ['turno' => ['label' => 'Turno'], 'empleado' => ['label' => 'Empleado']];
        for ($i = 1; $i <= $dias; $i++) $cols["d$i"] = ['label' => (string) $i];
        $cols['p'] = ['label' => 'Presentes', 'tipo' => 'entero'];

        return new Resultado($cols, $filas, agrupar: 'turno');
    }
}
