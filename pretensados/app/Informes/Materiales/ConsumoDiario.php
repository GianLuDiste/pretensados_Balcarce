<?php

namespace App\Informes\Materiales;

use App\Informes\Informe;
use App\Informes\Resultado;
use Illuminate\Support\Facades\DB;

/** Consumo diario de materiales: sale de la producción diaria (movimientos tipo P de STOCK_MP_MOV), ConsumoMP.frm. */
class ConsumoDiario extends Informe
{
    public string $codigo = 'mat-consumo-diario';
    public string $titulo = 'Consumo diario de materiales';
    public string $vb = 'ConsumoMP.frm';
    public bool $automatico = true;
    public bool $vertical = true;
    public ?string $ayuda = 'Materiales consumidos por la producción cargada en el día.';

    public function filtros(): array
    {
        return ['fecha' => ['tipo' => 'fecha', 'label' => 'Fecha', 'requerido' => true, 'defecto' => fn () => now()->toDateString()]];
    }

    public function resultado(array $f): Resultado
    {
        $filas = DB::table('stock_mp_mov as m')->leftJoin('materiales as mt', 'mt.CODIGO', '=', 'm.MATERIAL')
            ->where('m.TIPO_MOV', 'P')->whereDate('m.FECHA', $f['fecha'])
            ->groupBy('m.MATERIAL', 'mt.DESCRIPCION', 'm.IDUNIDAD', 'mt.Pcio_Costo')
            ->orderBy('mt.DESCRIPCION')
            ->selectRaw('m.MATERIAL codigo, mt.DESCRIPCION material, -SUM(m.CANTIDAD) cantidad, m.IDUNIDAD unidad,
                mt.Pcio_Costo costo, -SUM(m.CANTIDAD) * COALESCE(mt.Pcio_Costo, 0) importe')
            ->get();

        return new Resultado([
            'codigo' => ['label' => 'Código', 'tipo' => 'entero'], 'material' => ['label' => 'Material'],
            'cantidad' => ['label' => 'Cantidad', 'tipo' => 'decimal'], 'unidad' => ['label' => 'Unidad'],
            'costo' => ['label' => 'Costo unit.', 'tipo' => 'importe'], 'importe' => ['label' => 'Importe', 'tipo' => 'importe', 'total' => true],
        ], $filas);
    }
}
