<?php

namespace App\Informes\Personal;

use App\Informes\Informe;
use App\Informes\Resultado;
use Illuminate\Support\Facades\DB;

/**
 * Asistencia por empleado (InfAsist.frm, "Informe Asistencia"): cantidad de días por código de asistencia.
 * La versión totalizada (InfAsistT.frm) agrega los días hábiles cargados en el período ("Informe Asistencia Días").
 */
class AsistenciaEmpleado extends Informe
{
    public string $codigo = 'per-inf-asist-empleado';
    public string $titulo = 'Asistencia por empleado';
    public string $vb = 'InfAsist.frm';
    public bool $vertical = true;
    protected bool $totalizado = false;

    public function filtros(): array
    {
        return self::desdeMesActual() + ['empleado' => ['tipo' => 'select', 'label' => 'Empleado', 'opciones' => self::empleados()]];
    }

    public function resultado(array $f): Resultado
    {
        [$d, $h] = self::rango($f);
        $base = DB::table('asistencias as a')->join('empleados as e', 'e.CODIGO', '=', 'a.EMPLEADO')
            ->whereBetween(DB::raw('DATE(a.FECHA)'), [$d, $h])
            ->when($f['empleado'], fn ($q, $v) => $q->where('a.EMPLEADO', $v));
        $dias = (clone $base)->distinct()->count(DB::raw('DATE(a.FECHA)'));
        $filas = $base->groupBy('e.TURNO', 'e.DESCRIPCION', 'a.ASIST')
            ->orderBy('e.TURNO')->orderBy('e.DESCRIPCION')->orderBy('a.ASIST')
            ->selectRaw("CONCAT(COALESCE(e.TURNO, ''), ' · ', e.DESCRIPCION) empleado, COALESCE(NULLIF(a.ASIST, ''), '(vacío)') asist, COUNT(*) cant")
            ->get()
            ->map(fn ($r) => (array) $r + ['porc' => $dias ? 100 * $r->cant / $dias : 0]);

        $cols = ['empleado' => ['label' => 'Empleado'], 'asist' => ['label' => 'Asistencia'], 'cant' => ['label' => 'Días', 'tipo' => 'entero', 'total' => true]];
        if ($this->totalizado) $cols['porc'] = ['label' => '% de días hábiles', 'tipo' => 'porc'];

        return new Resultado($cols, $filas, agrupar: 'empleado', resumen: ['Días hábiles cargados' => $dias], totalGeneral: false);
    }
}
