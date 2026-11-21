<?php

namespace App\Informes\Personal;

use App\Informes\Informe;
use App\Informes\Resultado;
use Illuminate\Support\Facades\DB;

/** Listado de personal ("Informe Empleados", InfPers.frm) y planilla de talles (emptalle.rpt). */
class ListadoPersonal extends Informe
{
    public string $codigo = 'per-inf-listado';
    public string $titulo = 'Listado de personal';
    public string $vb = 'InfPers.frm';
    public bool $automatico = true;
    protected bool $talles = false;

    public function filtros(): array
    {
        return ['estado' => ['tipo' => 'radio', 'label' => 'Personal', 'defecto' => 'A', 'opciones' => ['A' => 'Activos', 'B' => 'Dados de baja', 'T' => 'Todos']]];
    }

    public function resultado(array $f): Resultado
    {
        $filas = DB::table('empleados as e')
            ->leftJoin('turnos as t', 't.CODIGO', '=', 'e.TURNO')
            ->leftJoin('obra social as o', 'o.CODIGO', '=', 'e.OBRA-SOCIAL')
            ->leftJoin('tipo documento as td', 'td.CODIGO', '=', 'e.TIPO-DOC')
            ->when(($f['estado'] ?? 'A') === 'A', fn ($q) => $q->where(fn ($w) => $w->whereNull('e.BAJA')->orWhere('e.BAJA', '!=', 'S')))
            ->when(($f['estado'] ?? 'A') === 'B', fn ($q) => $q->where('e.BAJA', 'S'))
            ->orderBy('e.DESCRIPCION')
            ->get(['e.CODIGO as codigo', 'e.DESCRIPCION as empleado', 't.DESCRIPCION as turno', 'e.DOMICILIO as domicilio', 'e.TELEFONO as telefono',
                DB::raw("CONCAT(COALESCE(td.DESCRIPCION, ''), ' ', COALESCE(e.`NRO-DOC`, '')) as documento"), 'e.CUIL as cuil',
                'e.FEC-NACIM as nacimiento', 'e.FEC-INGRESO as ingreso', 'e.FEC-EGRESO as egreso', 'o.DESCRIPCION as obra_social',
                'e.TALLE-CAMISA as camisa', 'e.TALLE-PANTALON as pantalon', 'e.TALLE-ZAPATO as zapato']);

        $cols = $this->talles
            ? ['empleado' => ['label' => 'Empleado'], 'turno' => ['label' => 'Turno'], 'camisa' => ['label' => 'Camisa'], 'pantalon' => ['label' => 'Pantalón'], 'zapato' => ['label' => 'Zapato']]
            : ['codigo' => ['label' => 'Legajo', 'tipo' => 'entero'], 'empleado' => ['label' => 'Empleado'], 'turno' => ['label' => 'Turno'],
                'documento' => ['label' => 'Documento'], 'cuil' => ['label' => 'CUIL'], 'domicilio' => ['label' => 'Domicilio'], 'telefono' => ['label' => 'Teléfono'],
                'nacimiento' => ['label' => 'Nacimiento', 'tipo' => 'fecha'], 'ingreso' => ['label' => 'Ingreso', 'tipo' => 'fecha'],
                'egreso' => ['label' => 'Egreso', 'tipo' => 'fecha'], 'obra_social' => ['label' => 'Obra social']];

        return new Resultado($cols, $filas, resumen: ['Empleados' => $filas->count()]);
    }
}
