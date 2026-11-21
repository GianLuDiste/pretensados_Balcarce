<?php

namespace App\Informes\Obras;

use App\Informes\Informe;
use App\Informes\Resultado;
use Illuminate\Support\Facades\DB;

/** Mano de obra en obras fuera de producción ("Detalle_Obras", InfMObras.frm): horas por empleado y obra en un período. */
class ManoObraObras extends Informe
{
    public string $codigo = 'obr-inf-mo';
    public string $titulo = 'Mano de obra en obras fuera de producción';
    public string $vb = 'InfMObras.frm';

    public function filtros(): array
    {
        return self::desdeMesActual() + ['obra' => ['tipo' => 'select', 'label' => 'Obra', 'opciones' => fn () => DB::table('obras')->orderByDesc('IdObra')->pluck('Descripcion', 'IdObra')->all()]];
    }

    public function resultado(array $f): Resultado
    {
        [$d, $h] = self::rango($f);
        $filas = DB::table('obras_detalle_mo as m')->join('obras as o', 'o.IdObra', '=', 'm.IdObra')->leftJoin('empleados as e', 'e.CODIGO', '=', 'm.IdEmpleado')
            ->whereBetween(DB::raw('DATE(m.Fecha)'), [$d, $h])->when($f['obra'], fn ($q, $v) => $q->where('m.IdObra', $v))
            ->orderBy('o.IdObra')->orderBy('m.Fecha')
            ->get([DB::raw("CONCAT(o.IdObra, ' – ', o.Descripcion) obra"), 'm.Fecha as fecha', 'e.DESCRIPCION as empleado', 'm.Cant_hs as horas', 'm.Costo_hora as costo', 'm.Costo_total as total']);

        return new Resultado([
            'obra' => ['label' => 'Obra'], 'fecha' => ['label' => 'Fecha', 'tipo' => 'fecha'], 'empleado' => ['label' => 'Empleado'],
            'horas' => ['label' => 'Horas', 'tipo' => 'decimal', 'total' => true], 'costo' => ['label' => 'Costo hora', 'tipo' => 'importe'],
            'total' => ['label' => 'Total', 'tipo' => 'importe', 'total' => true],
        ], $filas, agrupar: 'obra');
    }
}
