<?php

namespace App\Informes\Produccion;

use App\Informes\Informe;
use App\Informes\Resultado;
use Illuminate\Support\Facades\DB;

/** Movimientos de stock de artículos en un período ("Stock_Movimientos", InfStock.frm). */
class MovimientosStock extends Informe
{
    public string $codigo = 'pro-inf-movimientos';
    public string $titulo = 'Movimientos de stock de artículos';
    public string $vb = 'InfStock.frm';

    public function filtros(): array
    {
        return self::desdeMesActual() + [
            'motivo' => ['tipo' => 'select', 'label' => 'Tipo de movimiento',
                'opciones' => fn () => DB::table('motivos_stock')->orderBy('Descripcion')->pluck('Descripcion', 'IdMotivo')->all()],
            'articulo' => ['tipo' => 'select', 'label' => 'Artículo', 'opciones' => self::articulos()],
        ];
    }

    public function resultado(array $f): Resultado
    {
        [$d, $h] = self::rango($f);
        $filas = DB::table('stock_art_mov as m')
            ->join('articulos as a', 'a.CODIGO', '=', 'm.ARTICULO')
            ->leftJoin('motivos_stock as mo', 'mo.IdMotivo', '=', 'm.TIPO_MOV')
            ->whereBetween(DB::raw('DATE(m.FECHA)'), [$d, $h])
            ->when($f['motivo'], fn ($q, $v) => $q->where('m.TIPO_MOV', $v))
            ->when($f['articulo'], fn ($q, $v) => $q->where('m.ARTICULO', $v))
            ->orderBy('mo.Descripcion')->orderBy('m.FECHA')
            ->selectRaw("COALESCE(mo.Descripcion, m.TIPO_MOV) motivo, m.FECHA fecha, a.IDENTIFICACION articulo,
                CASE WHEN m.SENTIDO = 'S' THEN -ABS(m.CANTIDAD) ELSE ABS(m.CANTIDAD) END cantidad,
                CASE WHEN m.TIPO_MOV = 'O' THEN m.IdRem_Obra ELSE NULLIF(m.REMITO, 0) END remito,
                m.LOTE_PROD lote, m.Turno turno, m.Costo costo,
                COALESCE(m.Costo, 0) * CASE WHEN m.SENTIDO = 'S' THEN -ABS(m.CANTIDAD) ELSE ABS(m.CANTIDAD) END importe,
                m.Observaciones obs")
            ->get();

        return new Resultado([
            'motivo' => ['label' => 'Motivo'], 'fecha' => ['label' => 'Fecha', 'tipo' => 'fecha'], 'articulo' => ['label' => 'Artículo'],
            'cantidad' => ['label' => 'Cantidad', 'tipo' => 'cantidad', 'total' => true], 'remito' => ['label' => 'Remito'],
            'lote' => ['label' => 'Lote'], 'turno' => ['label' => 'Turno'], 'costo' => ['label' => 'Costo', 'tipo' => 'importe'],
            'importe' => ['label' => 'Importe', 'tipo' => 'importe', 'total' => true], 'obs' => ['label' => 'Observaciones'],
        ], $filas, agrupar: 'motivo');
    }
}
