<?php

namespace App\Informes\Tablas;

use App\Informes\Informe;
use App\Informes\Resultado;
use Illuminate\Support\Facades\DB;

/** Sobres de clientes (Sobres.frm: combinación con Sobres.doc). Imprime un sobre por destinatario. */
class SobresClientes extends Informe
{
    public string $codigo = 'tab-sobres-clientes';
    public string $titulo = 'Sobres de clientes';
    public string $vb = 'Sobres.frm';
    public ?string $vistaImpresion = 'informes.sobres';
    public ?string $ayuda = 'Filtrá los destinatarios y tocá Imprimir: sale un sobre por página (formato DL 22 × 11 cm).';
    protected string $tabla = 'clientes';

    public function filtros(): array
    {
        return [
            'texto' => ['tipo' => 'texto', 'label' => 'Razón social contiene'],
            'ciudad' => ['tipo' => 'select', 'label' => 'Localidad', 'opciones' => fn () => DB::table('ciudades')->orderBy('DESCRIPCION')->pluck('DESCRIPCION', 'CODIGO')->all()],
        ];
    }

    public function resultado(array $f): Resultado
    {
        $filas = DB::table("{$this->tabla} as x")->leftJoin('ciudades as c', 'c.CODIGO', '=', 'x.LOCALIDAD')->leftJoin('provincias as p', 'p.CODIGO', '=', 'x.PROVINCIA')
            ->when($f['texto'], fn ($q, $v) => $q->where('x.RAZON-SOCIAL', 'like', "%{$v}%"))
            ->when($f['ciudad'], fn ($q, $v) => $q->where('x.LOCALIDAD', $v))
            ->orderBy('x.RAZON-SOCIAL')
            ->get(['x.CODIGO as codigo', 'x.RAZON-SOCIAL as nombre', 'x.DIRECCION as direccion', 'x.COD-POSTAL as cp', 'c.DESCRIPCION as localidad', 'p.DESCRIPCION as provincia']);

        return new Resultado(['codigo' => ['label' => 'Código', 'tipo' => 'entero'], 'nombre' => ['label' => 'Destinatario'], 'direccion' => ['label' => 'Dirección'],
            'cp' => ['label' => 'CP'], 'localidad' => ['label' => 'Localidad'], 'provincia' => ['label' => 'Provincia']], $filas, resumen: ['Sobres' => $filas->count()]);
    }
}
