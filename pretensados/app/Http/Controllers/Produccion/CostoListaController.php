<?php

namespace App\Http\Controllers\Produccion;

use App\Http\Controllers\Controller;
use App\Services\CostoArticulos;
use App\Services\ListasCostos;
use Illuminate\Http\Request;
use Illuminate\Support\Facades\DB;
use Illuminate\Validation\Rule;

/**
 * "Actualizar costos" (desde Artículos; reemplaza a Listas de costos, LCostos.frm):
 *   1. create/store: se arma una lista nueva NO activa, calculada con el Sistema de Costos o copiando la vigente
 *      (o se sigue con una lista en preparación).
 *   2. show/update: comparativa vigente vs nueva, se corrige a mano, se guarda y se activa.
 * Las listas históricas (anteriores a la vigente) se ven en modo consulta.
 */
class CostoListaController extends Controller
{
    public const ORIGENES = ['calcular' => 'Calcular con el Sistema de Costos', 'vigente' => 'Copiar la lista vigente'];

    public function create()
    {
        return view('produccion.costos_origen', [
            'nombre'      => ListasCostos::nombreSugerido(),
            'vigente'     => ListasCostos::vigente(),
            'preparacion' => ListasCostos::enPreparacion(),
        ]);
    }

    public function store(Request $r)
    {
        $d = $r->validate([
            'nombre' => ['required', 'string', 'max:50', Rule::unique('costos', 'DESCRIPCION')],
            'origen' => ['required', Rule::in(array_keys(self::ORIGENES))],
        ], ['nombre.unique' => 'Ya existe una lista con ese nombre.'], ['nombre' => 'nombre de la lista']);

        $vigente = ListasCostos::vigente();
        if ($d['origen'] === 'vigente' && ! $vigente) {
            return back()->withInput()->withErrors(['origen' => 'No hay lista vigente para copiar.']);
        }
        $costos = $d['origen'] === 'calcular' ? CostoArticulos::calcular() : ListasCostos::costos($vigente->CODIGO);
        $cod = DB::transaction(fn () => ListasCostos::crear(mb_strtoupper(trim($d['nombre'])), $costos));

        return redirect()->route('pro-articulos.costos.show', $cod)
            ->with('ok', "Lista {$cod} creada ({$this->minus(self::ORIGENES[$d['origen']])}). Revisala y activala cuando esté lista.");
    }

    public function show(int $lista)
    {
        $l = $this->lista($lista);
        $vigente = ListasCostos::vigente();
        $estado = ListasCostos::estado($l);
        $nuevos = ListasCostos::costos($lista);
        $actuales = $vigente ? ListasCostos::costos($vigente->CODIGO) : [];

        $filas = DB::table('articulos as a')->leftJoin('tipos de articulo as t', 't.CODIGO', '=', 'a.TIPO')
            ->orderBy('a.IDENTIFICACION')->get(['a.CODIGO', 'a.IDENTIFICACION', 'a.DESCRIPCION', 't.DESCRIPCION as TIPO_DESC', 'a.TIPO'])
            ->each(function ($a) use ($nuevos, $actuales) {
                $a->actual = $actuales[$a->CODIGO] ?? null;
                $a->falta = ! array_key_exists($a->CODIGO, $nuevos);       // artículo dado de alta después de armar la lista
                $a->nuevo = $a->falta ? $a->actual : $nuevos[$a->CODIGO];
                $a->variacion = $a->actual > 0 && $a->nuevo !== null ? ($a->nuevo / $a->actual - 1) * 100 : null;
            });

        return view('produccion.costos_lista', [
            'lista'    => $l,
            'estado'   => $estado,
            'vigente'  => $vigente,
            'filas'    => $filas,
            'resumen'  => $this->resumen($filas),
            'tipos'    => DB::table('tipos de articulo')->orderBy('DESCRIPCION')->pluck('DESCRIPCION', 'CODIGO')->all(),
            'editable' => $estado === 'preparacion' && auth()->user()->puedeModificar('pro-articulos'),
        ]);
    }

    public function update(Request $r, int $lista)
    {
        $l = $this->lista($lista);
        if (ListasCostos::estado($l) !== 'preparacion') {
            return back()->withErrors(['lista' => 'Solo se pueden modificar las listas en preparación.']);
        }
        $this->grilla($r, 'costos');
        $d = $r->validate([
            'nombre'   => ['required', 'string', 'max:50', Rule::unique('costos', 'DESCRIPCION')->ignore($lista, 'CODIGO')],
            'costos'   => ['required', 'array'],
            'costos.*' => ['nullable', 'numeric', 'min:0'],
            'accion'   => ['nullable', Rule::in(['guardar', 'activar'])],
        ], ['nombre.unique' => 'Ya existe una lista con ese nombre.'], ['nombre' => 'nombre de la lista', 'costos.*' => 'costo']);

        $costos = collect($d['costos'])->mapWithKeys(fn ($v, $art) => [(int) $art => (float) ($v ?? 0)])->all();
        $activar = ($d['accion'] ?? null) === 'activar';

        DB::transaction(function () use ($lista, $d, $costos, $activar) {
            DB::table('costos')->where('CODIGO', $lista)->update(['DESCRIPCION' => mb_strtoupper(trim($d['nombre']))]);
            ListasCostos::reemplazarItems($lista, $costos);
            if ($activar) {
                DB::table('costos')->where('CODIGO', $lista)->update(['FECHA' => now()->toDateString()]);
                ListasCostos::activar($lista);
            }
        });

        return $activar
            ? redirect()->route('pro-articulos.index')->with('ok', "Lista {$lista} activada: es el costo vigente de los artículos.")
            : redirect()->route('pro-articulos.costos.show', $lista)->with('ok', "Lista {$lista} guardada (sigue en preparación).");
    }

    /** Vuelve a calcular toda la lista con el Sistema de Costos (pisa las correcciones a mano). */
    public function recalcular(int $lista)
    {
        $l = $this->lista($lista);
        if (ListasCostos::estado($l) !== 'preparacion') {
            return back()->withErrors(['lista' => 'Solo se pueden recalcular las listas en preparación.']);
        }
        $costos = CostoArticulos::calcular();
        DB::transaction(fn () => ListasCostos::reemplazarItems($lista, DB::table('articulos')->pluck('CODIGO')->mapWithKeys(fn ($a) => [$a => $costos[$a] ?? 0])->all()));

        return redirect()->route('pro-articulos.costos.show', $lista)->with('ok', "Lista {$lista} recalculada con el Sistema de Costos.");
    }

    /** Descarta una lista en preparación. */
    public function destroy(int $lista)
    {
        $l = $this->lista($lista);
        if (ListasCostos::estado($l) !== 'preparacion') {
            return back()->withErrors(['lista' => 'Solo se pueden descartar las listas en preparación.']);
        }
        DB::transaction(function () use ($lista) {
            DB::table('costos items')->where('LISTA', $lista)->delete();
            DB::table('costos')->where('CODIGO', $lista)->delete();
        });

        return redirect()->route('pro-articulos.index')->with('ok', "Lista {$lista} ({$l->DESCRIPCION}) descartada.");
    }

    /** cmdPrint del VB (reporte InfCosto). */
    public function imprimir(int $lista)
    {
        $l = $this->lista($lista);
        $costos = ListasCostos::costos($lista);

        return view('produccion.costos_print', [
            'lista' => $l,
            'items' => DB::table('articulos')->orderBy('IDENTIFICACION')->get(['CODIGO', 'IDENTIFICACION', 'DESCRIPCION'])
                ->each(function ($a) use ($costos) { $a->COSTO = $costos[$a->CODIGO] ?? 0; }),
        ]);
    }

    // ------------------------------------------------------------------

    private function lista(int $lista): object
    {
        return DB::table('costos')->where('CODIGO', $lista)->first() ?? abort(404);
    }

    private function resumen($filas): array
    {
        $comparables = $filas->filter(fn ($a) => $a->variacion !== null);

        return [
            'articulos' => $filas->count(),
            'suben'     => $comparables->filter(fn ($a) => $a->variacion > 0.0001)->count(),
            'bajan'     => $comparables->filter(fn ($a) => $a->variacion < -0.0001)->count(),
            'nuevos'    => $filas->filter(fn ($a) => ! ($a->actual > 0) && $a->nuevo > 0)->count(),
            'sinCosto'  => $filas->filter(fn ($a) => ! ($a->nuevo > 0))->count(),
            'faltan'    => $filas->where('falta', true)->count(),
            'promedio'  => $comparables->isEmpty() ? null : $comparables->avg('variacion'),
            'mayor'     => $comparables->isEmpty() ? null : $comparables->max('variacion'),
        ];
    }

    private function minus(string $s): string
    {
        return mb_strtolower(mb_substr($s, 0, 1)) . mb_substr($s, 1);
    }
}
