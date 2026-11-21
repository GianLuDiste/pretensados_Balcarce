<?php

namespace App\Http\Controllers\Produccion;

use App\Http\Controllers\Controller;
use App\Services\CostoArticulos;
use App\Services\Stock;
use Illuminate\Http\Request;
use Illuminate\Support\Facades\DB;
use Illuminate\Validation\Rule;

/**
 * Listas de costos de artículos (LCostos.frm): COSTOS (cabecera) + COSTOS ITEMS (costo por artículo).
 * Una sola lista es la Activa: al activarla se copian sus costos a ARTICULOS.COSTO / LISTA-ACT.
 * Al crear una lista nueva el VB preguntaba de dónde tomar los costos: Sistema de Costos, lista activa o vacía.
 */
class ListaCostoController extends Controller
{
    public const ORIGENES = ['calcular' => 'Calcular con el Sistema de Costos', 'activa' => 'Copiar la lista activa', 'vacia' => 'Vacía (todo en cero)'];

    public function index(Request $r)
    {
        $listas = DB::table('costos')
            ->when($r->filled('q'), fn ($q) => $q->where('DESCRIPCION', 'like', '%' . $r->q . '%'))
            ->orderByDesc('CODIGO')->paginate(25)->withQueryString();

        return view('produccion.costos_index', ['listas' => $listas, 'activa' => Stock::listaActiva()]);
    }

    public function create(Request $r)
    {
        $origen = $r->validate(['origen' => ['nullable', Rule::in(array_keys(self::ORIGENES))]])['origen'] ?? null;
        if (! $origen) {
            return view('produccion.costos_origen', ['origenes' => self::ORIGENES]);
        }

        $costos = match ($origen) {
            'calcular' => CostoArticulos::calcular(),
            'activa'   => DB::table('costos items')->where('LISTA', Stock::listaActiva())->pluck('COSTO', 'ARTICULO')->all(),
            default    => [],
        };

        return view('produccion.costos_form', [
            'lista'   => (object) ['CODIGO' => null, 'DESCRIPCION' => '', 'FECHA' => now()->toDateString(), 'ACTIVA' => 'N'],
            'items'   => $this->articulos($costos),
            'origen'  => self::ORIGENES[$origen],
        ]);
    }

    public function store(Request $r)
    {
        $d = $this->validar($r, null);
        DB::table('contador lcostos')->increment('ULTIMO');
        $cod = (int) DB::table('contador lcostos')->value('ULTIMO');
        DB::table('costos')->insert(['CODIGO' => $cod, 'DESCRIPCION' => $d['descripcion'], 'FECHA' => $d['fecha'], 'ACTIVA' => 'N']);
        $msg = $this->grabarItems($cod, $d);

        return redirect()->route('pro-costos.edit', $cod)->with('ok', "Lista de costos {$cod} creada. {$msg}");
    }

    public function edit(int $lista)
    {
        $l = DB::table('costos')->where('CODIGO', $lista)->first() ?? abort(404);

        return view('produccion.costos_form', [
            'lista'  => $l,
            'items'  => $this->articulos(DB::table('costos items')->where('LISTA', $lista)->pluck('COSTO', 'ARTICULO')->all()),
            'origen' => null,
        ]);
    }

    public function update(Request $r, int $lista)
    {
        DB::table('costos')->where('CODIGO', $lista)->exists() || abort(404);
        $d = $this->validar($r, $lista);
        DB::table('costos')->where('CODIGO', $lista)->update(['DESCRIPCION' => $d['descripcion'], 'FECHA' => $d['fecha']]);
        $msg = $this->grabarItems($lista, $d);

        return redirect()->route('pro-costos.edit', $lista)->with('ok', "Lista de costos {$lista} actualizada. {$msg}");
    }

    /** cmdPrint del VB (reporte InfCosto). */
    public function imprimir(int $lista)
    {
        $l = DB::table('costos')->where('CODIGO', $lista)->first() ?? abort(404);

        return view('produccion.costos_print', [
            'lista' => $l,
            'items' => $this->articulos(DB::table('costos items')->where('LISTA', $lista)->pluck('COSTO', 'ARTICULO')->all()),
        ]);
    }

    // ------------------------------------------------------------------

    /** "Lista Articulos" con el costo de cada uno. */
    private function articulos(array $costos)
    {
        return DB::table('articulos')->orderBy('IDENTIFICACION')->get(['CODIGO', 'IDENTIFICACION', 'DESCRIPCION'])
            ->each(function ($a) use ($costos) { $a->COSTO = round((float) ($costos[$a->CODIGO] ?? 0), 3); });
    }

    private function validar(Request $r, ?int $lista): array
    {
        $this->grilla($r, 'costos');

        return $r->validate([
            'descripcion' => ['required', 'string', 'max:50', Rule::unique('costos', 'DESCRIPCION')->ignore($lista, 'CODIGO')],
            'fecha'       => ['required', 'date'],
            'activa'      => ['nullable', 'boolean'],
            'costos'      => ['required', 'array'],
            'costos.*'    => ['nullable', 'numeric', 'min:0'],
        ], ['descripcion.unique' => 'Ya existe una lista con ese nombre.'], ['descripcion' => 'nombre', 'costos.*' => 'costo']);
    }

    /** Grabo() del VB: reemplaza los ítems y, si se marcó Activa, la activa y actualiza el costo de los artículos. */
    private function grabarItems(int $cod, array $d): string
    {
        $costos = collect($d['costos'])->mapWithKeys(fn ($v, $art) => [(int) $art => (float) ($v ?? 0)]);
        DB::table('costos items')->where('LISTA', $cod)->delete();
        foreach ($costos->chunk(200) as $parte) {
            DB::table('costos items')->insert($parte->map(fn ($c, $art) => ['LISTA' => $cod, 'ARTICULO' => $art, 'COSTO' => $c])->values()->all());
        }

        if (! empty($d['activa'])) {
            DB::table('costos')->where('CODIGO', '!=', $cod)->update(['ACTIVA' => 'N']);
            DB::table('costos')->where('CODIGO', $cod)->update(['ACTIVA' => 'S']);
            foreach ($costos as $art => $c) {
                DB::table('articulos')->where('CODIGO', $art)->update(['COSTO' => $c, 'LISTA-ACT' => $cod]);
            }
            return 'Es la lista activa: se actualizó el costo de los artículos.';
        }

        return DB::table('costos')->where('ACTIVA', 'S')->exists() ? '' : '¡No hay ninguna lista marcada como activa!';
    }
}
