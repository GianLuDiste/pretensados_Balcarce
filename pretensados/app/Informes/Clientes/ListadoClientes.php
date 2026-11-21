<?php

namespace App\Informes\Clientes;

use App\Informes\Informe;
use App\Informes\Resultado;
use Illuminate\Support\Facades\DB;

/** Listado de clientes (InfCltes.frm: "Informe Cltes" / "Informe Cltes con mov"), por localidad. */
class ListadoClientes extends Informe
{
    public string $codigo = 'fac-clientes-listado';
    public string $titulo = 'Listado de clientes';
    public string $vb = 'InfCltes.frm';

    public function filtros(): array
    {
        return [
            'ciudad' => ['tipo' => 'select', 'label' => 'Localidad', 'opciones' => fn () => DB::table('ciudades')->orderBy('DESCRIPCION')->pluck('DESCRIPCION', 'CODIGO')->all()],
            'alcance' => ['tipo' => 'radio', 'label' => 'Clientes', 'defecto' => 'T', 'opciones' => ['T' => 'Todos', 'M' => 'Con movimientos']],
        ];
    }

    public function resultado(array $f): Resultado
    {
        $filas = DB::table('clientes as c')->leftJoin('ciudades as ci', 'ci.CODIGO', '=', 'c.LOCALIDAD')->leftJoin('provincias as p', 'p.CODIGO', '=', 'c.PROVINCIA')
            ->when($f['ciudad'], fn ($q, $v) => $q->where('c.LOCALIDAD', $v))
            ->when(($f['alcance'] ?? 'T') === 'M', fn ($q) => $q->where(fn ($w) => $w
                ->whereExists(fn ($e) => $e->from('cta cte as cc')->whereColumn('cc.CLIENTE', 'c.CODIGO'))
                ->orWhereExists(fn ($e) => $e->from('remitos as r')->whereColumn('r.CLIENTE', 'c.CODIGO'))
                ->orWhereExists(fn ($e) => $e->from('ordenes compra as o')->whereColumn('o.CLIENTE', 'c.CODIGO'))))
            ->orderBy('ci.DESCRIPCION')->orderBy('c.RAZON-SOCIAL')
            ->get(['ci.DESCRIPCION as localidad', 'c.CODIGO as codigo', 'c.RAZON-SOCIAL as cliente', 'c.DIRECCION as direccion', 'c.COD-POSTAL as cp',
                'p.DESCRIPCION as provincia', 'c.TELEFONO as telefono', 'c.FAX as fax', 'c.CONTACTO as contacto']);

        return new Resultado([
            'localidad' => ['label' => 'Localidad'], 'codigo' => ['label' => 'Código', 'tipo' => 'entero'], 'cliente' => ['label' => 'Razón social'],
            'direccion' => ['label' => 'Dirección'], 'cp' => ['label' => 'CP'], 'provincia' => ['label' => 'Provincia'],
            'telefono' => ['label' => 'Teléfono'], 'fax' => ['label' => 'Fax'], 'contacto' => ['label' => 'Contacto'],
        ], $filas, agrupar: 'localidad', resumen: ['Clientes' => $filas->count()]);
    }
}
