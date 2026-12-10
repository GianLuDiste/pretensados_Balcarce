<?php

namespace App\Http\Controllers\Produccion;

use App\Http\Controllers\Controller;
use App\Services\ListasCostos;
use Illuminate\Http\Request;
use Illuminate\Support\Facades\DB;
use Illuminate\Validation\Rule;

/**
 * Artículos (Articulos.frm) con su costo vigente e historial de costos (absorbe a Listas de costos, LCostos.frm).
 * Pantalla lista + ficha: la fila elegida viaja en ?sel=<código>, el alta en ?nuevo=1.
 * El costo del artículo es el de la lista vigente: al cargarlo o cambiarlo se graba en esa lista.
 */
class ArticuloController extends Controller
{
    /** Tablas donde se usa un artículo: con alguna de estas no se puede eliminar. (COSTOS ITEMS se borra con él.) */
    private const REFERENCIAS = [
        'stocks' => 'ARTICULO', 'stock_art_mov' => 'ARTICULO', 'remitos items' => 'ARTICULO', 'cotizaciones_items' => 'Articulo',
        'facturas items' => 'ARTICULO', 'produccion diaria' => 'ARTICULO', 'oc items' => 'ARTICULO', 'articulos_insumos' => 'ARTICULO',
    ];

    public function index(Request $r)
    {
        $r->session()->put('filtros.pro-articulos', $r->except(['sel', 'nuevo', 'historial']));
        $vigente = ListasCostos::vigente();
        $modifica = $r->user()->puedeModificar('pro-articulos');

        $filas = $this->consulta($r)->paginate(25)->withQueryString();
        $costos = $vigente ? ListasCostos::costos($vigente->CODIGO, $filas->pluck('CODIGO')->all()) : [];

        $sel = $r->filled('sel') ? DB::table('articulos')->where('CODIGO', (int) $r->query('sel'))->first() : null;
        $nuevo = ! $sel && $r->boolean('nuevo') && $modifica;

        return view('produccion.articulos', [
            'filas'        => $filas,
            'costos'       => $costos,
            'vigente'      => $vigente,
            'preparacion'  => ListasCostos::enPreparacion(),
            'sinCosto'     => $this->cantidadSinCosto($vigente),
            'tipos'        => DB::table('tipos de articulo')->orderBy('DESCRIPCION')->pluck('DESCRIPCION', 'CODIGO')->all(),
            'sel'          => $sel,
            'nuevo'        => $nuevo,
            'costoSel'     => $sel && $vigente ? (ListasCostos::costos($vigente->CODIGO, [$sel->CODIGO])[$sel->CODIGO] ?? null) : null,
            'historial'    => $sel ? $this->historial($sel->CODIGO, $r->query('historial') === 'todas') : collect(),
            'usos'         => $sel ? $this->usos($sel->CODIGO) : [],
            'modifica'     => $modifica,
        ]);
    }

    public function create()
    {
        return $this->irAFicha(['nuevo' => 1]);
    }

    public function edit(int $id)
    {
        DB::table('articulos')->where('CODIGO', $id)->exists() || abort(404);

        return $this->irAFicha(['sel' => $id]);
    }

    public function store(Request $r)
    {
        $d = $this->validar($r, null);
        $vigente = ListasCostos::vigente();

        $id = DB::table('articulos')->insertGetId([
            'IDENTIFICACION' => $d['identificacion'], 'DESCRIPCION' => $d['descripcion'], 'TIPO' => $d['tipo'],
            'COSTO' => $d['costo'] ?? 0, 'LISTA-ACT' => $vigente->CODIGO ?? 0,
        ], 'CODIGO');
        // El artículo nuevo entra en la lista vigente (antes quedaba afuera y se cotizaba con costo 0)
        $msg = ListasCostos::grabarCostoVigente($id, (float) ($d['costo'] ?? 0)) ? '' : ' No hay lista de costos vigente: el costo no se grabó.';

        return $this->irAFicha(['sel' => $id])->with('ok', "Artículo {$id} creado.{$msg}");
    }

    public function update(Request $r, int $id)
    {
        DB::table('articulos')->where('CODIGO', $id)->exists() || abort(404);
        $d = $this->validar($r, $id);

        DB::table('articulos')->where('CODIGO', $id)->update([
            'IDENTIFICACION' => $d['identificacion'], 'DESCRIPCION' => $d['descripcion'], 'TIPO' => $d['tipo'],
        ]);
        if (array_key_exists('costo', $d) && $d['costo'] !== null) {
            ListasCostos::grabarCostoVigente($id, (float) $d['costo']);
        }

        return $this->irAFicha(['sel' => $id])->with('ok', "Artículo {$id} actualizado.");
    }

    public function destroy(int $id)
    {
        DB::table('articulos')->where('CODIGO', $id)->exists() || abort(404);
        if ($usos = $this->usos($id)) {
            return back()->withErrors(['fila' => 'No puede eliminarse: está en uso en ' . implode(', ', array_keys($usos)) . '.']);
        }

        DB::transaction(function () use ($id) {
            DB::table('costos items')->where('ARTICULO', $id)->delete();
            DB::table('articulos')->where('CODIGO', $id)->delete();
        });

        return redirect()->route('pro-articulos.index', session('filtros.pro-articulos', []))->with('ok', "Artículo {$id} eliminado.");
    }

    public function imprimir(Request $r)
    {
        $vigente = ListasCostos::vigente();
        $filas = $this->consulta($r)->get();

        return view('produccion.articulos_print', [
            'filas'   => $filas,
            'costos'  => $vigente ? ListasCostos::costos($vigente->CODIGO) : [],
            'vigente' => $vigente,
        ]);
    }

    // ------------------------------------------------------------------

    private function irAFicha(array $param)
    {
        session()->reflash();

        return redirect()->route('pro-articulos.index', array_merge(session('filtros.pro-articulos', []), $param));
    }

    private function consulta(Request $r)
    {
        return DB::table('articulos as a')->leftJoin('tipos de articulo as t', 't.CODIGO', '=', 'a.TIPO')
            ->when($r->filled('q'), function ($q) use ($r) {
                $t = '%' . $r->q . '%';
                $q->where(fn ($w) => $w->where('a.IDENTIFICACION', 'like', $t)->orWhere('a.DESCRIPCION', 'like', $t)
                    ->when(ctype_digit((string) $r->q), fn ($w) => $w->orWhere('a.CODIGO', (int) $r->q)));
            })
            ->when($r->filled('tipo'), fn ($q) => $q->where('a.TIPO', (int) $r->tipo))
            ->orderBy('a.IDENTIFICACION')
            ->select('a.CODIGO', 'a.IDENTIFICACION', 'a.DESCRIPCION', 'a.TIPO', 't.DESCRIPCION as TIPO_DESC');
    }

    private function cantidadSinCosto(?object $vigente): int
    {
        if (! $vigente) return DB::table('articulos')->count();
        $conCosto = DB::table('costos items')->where('LISTA', $vigente->CODIGO)->where('COSTO', '>', 0)->distinct()->count('ARTICULO');

        return max(0, DB::table('articulos')->count() - $conCosto);
    }

    /** Costo del artículo en cada lista (la más nueva primero), con la variación contra la lista anterior. */
    private function historial(int $art, bool $todas)
    {
        $filas = DB::table('costos items as i')->join('costos as c', 'c.CODIGO', '=', 'i.LISTA')
            ->where('i.ARTICULO', $art)->orderByDesc('c.CODIGO')
            ->get(['c.CODIGO', 'c.DESCRIPCION', 'c.FECHA', 'c.ACTIVA', 'i.COSTO'])->values();

        $total = $filas->count();
        $filas = $filas->map(function ($f, $i) use ($filas) {
            $ant = $filas[$i + 1]->COSTO ?? null;
            $f->COSTO = (float) $f->COSTO;
            $f->variacion = $ant !== null && (float) $ant > 0 ? ($f->COSTO / (float) $ant - 1) * 100 : null;
            $f->estado = ListasCostos::estado($f);
            return $f;
        });

        return (object) ['filas' => $todas ? $filas : $filas->take(6), 'total' => $total, 'todas' => $todas];
    }

    /** [tabla => cantidad] donde se usa el artículo. */
    private function usos(int $id): array
    {
        return collect(self::REFERENCIAS)->map(fn ($col, $t) => DB::table($t)->where($col, $id)->count())->filter()->all();
    }

    private function validar(Request $r, ?int $id): array
    {
        $r->merge([
            'identificacion' => mb_strtoupper(trim((string) $r->input('identificacion'))),
            'descripcion'    => ($d = trim((string) $r->input('descripcion'))) === '' ? null : $d,
            'costo'          => ($c = trim((string) $r->input('costo'))) === '' ? null : str_replace(',', '.', $c),
        ]);

        return $r->validate([
            'identificacion' => ['required', 'string', 'max:50', Rule::unique('articulos', 'IDENTIFICACION')->ignore($id, 'CODIGO')],
            'descripcion'    => ['nullable', 'string', 'max:50'],
            'tipo'           => ['required', Rule::exists('tipos de articulo', 'CODIGO')],
            'costo'          => ['nullable', 'numeric', 'min:0'],
        ], ['identificacion.unique' => 'Ya existe un artículo con esa identificación.'], [
            'identificacion' => 'identificación', 'descripcion' => 'descripción', 'tipo' => 'tipo de artículo', 'costo' => 'costo vigente',
        ]);
    }
}
