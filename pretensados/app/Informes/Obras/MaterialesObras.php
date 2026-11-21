<?php

namespace App\Informes\Obras;

use App\Informes\Informe;
use App\Informes\Resultado;
use Illuminate\Support\Facades\DB;

/** Materiales entregados en obras ("Materiales_x_Obra", InfMatOb.frm). */
class MaterialesObras extends Informe
{
    public string $codigo = 'obr-inf-materiales';
    public string $titulo = 'Materiales entregados en obras';
    public string $vb = 'InfMatOb.frm';

    public function filtros(): array
    {
        return self::desdeMesActual() + ['obra' => ['tipo' => 'select', 'label' => 'Obra', 'opciones' => fn () => DB::table('obras')->orderByDesc('IdObra')->pluck('Descripcion', 'IdObra')->all()]];
    }

    public function resultado(array $f): Resultado
    {
        [$d, $h] = self::rango($f);
        $filas = DB::table('remitos_obras_items as i')->join('remitos_obras as r', 'r.IdRemito', '=', 'i.IdRemito')->join('obras as o', 'o.IdObra', '=', 'r.IdObra')
            ->leftJoin('articulos as a', 'a.CODIGO', '=', 'i.Articulo')->leftJoin('materiales as m', 'm.CODIGO', '=', 'i.Material')
            ->whereBetween(DB::raw('DATE(r.Fecha)'), [$d, $h])->when($f['obra'], fn ($q, $v) => $q->where('r.IdObra', $v))
            ->orderBy('o.IdObra')->orderBy('r.Fecha')
            ->get([DB::raw("CONCAT(o.IdObra, ' – ', o.Descripcion) obra"), 'r.Fecha as fecha', 'r.IdRemito as remito',
                DB::raw("CASE WHEN i.Tipo_mat = 'M' THEN m.DESCRIPCION ELSE a.IDENTIFICACION END detalle"), 'i.CANTIDAD as cantidad', 'i.IMP-TOTAL as importe']);

        return new Resultado([
            'obra' => ['label' => 'Obra'], 'fecha' => ['label' => 'Fecha', 'tipo' => 'fecha'], 'remito' => ['label' => 'Remito'], 'detalle' => ['label' => 'Artículo / material'],
            'cantidad' => ['label' => 'Cantidad', 'tipo' => 'cantidad'], 'importe' => ['label' => 'Importe', 'tipo' => 'importe', 'total' => true],
        ], $filas, agrupar: 'obra');
    }
}
