<?php

namespace App\Informes\Pedidos;

use App\Informes\Informe;
use App\Informes\Resultado;
use Illuminate\Support\Facades\DB;

/** Informes › Carga de camiones ("Informe Cargas", InfCargas.frm): importes de carga por empleado (tabla CARGAS). */
class CargaCamiones extends Informe
{
    public string $codigo = 'ped-inf-cargas';
    public string $titulo = 'Carga de camiones';
    public string $vb = 'InfCargas.frm';

    public function filtros(): array
    {
        return self::desdeMesActual() + ['empleado' => ['tipo' => 'select', 'label' => 'Empleado', 'opciones' => self::empleados()]];
    }

    public function resultado(array $f): Resultado
    {
        [$d, $h] = self::rango($f);
        $filas = DB::table('cargas as g')->leftJoin('empleados as e', 'e.CODIGO', '=', 'g.EMPLEADO')
            ->leftJoin('remitos as r', 'r.NRO-INT', '=', 'g.REMITO')->leftJoin('clientes as c', 'c.CODIGO', '=', 'r.CLIENTE')
            ->whereBetween(DB::raw('DATE(g.FECHA)'), [$d, $h])
            ->when($f['empleado'], fn ($q, $v) => $q->where('g.EMPLEADO', $v))
            ->orderBy('e.DESCRIPCION')->orderBy('g.FECHA')
            ->get(['e.DESCRIPCION as empleado', 'g.FECHA as fecha', 'r.NUMERO as remito', 'c.RAZON-SOCIAL as cliente', 'g.IMPORTE as importe']);

        return new Resultado([
            'empleado' => ['label' => 'Empleado'], 'fecha' => ['label' => 'Fecha', 'tipo' => 'fecha'], 'remito' => ['label' => 'Remito'],
            'cliente' => ['label' => 'Cliente'], 'importe' => ['label' => 'Importe', 'tipo' => 'importe', 'total' => true],
        ], $filas, agrupar: 'empleado', notas: $filas->isEmpty() ? ['La tabla de cargas del sistema anterior no tiene registros.'] : []);
    }
}
