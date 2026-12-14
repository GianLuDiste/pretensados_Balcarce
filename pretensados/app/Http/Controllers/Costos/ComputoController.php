<?php

namespace App\Http\Controllers\Costos;

use App\Http\Controllers\Controller;
use App\Services\ComputoCostos;
use Illuminate\Http\Request;
use Illuminate\Support\Facades\DB;
use Illuminate\Validation\Rule;

/**
 * Cómputo de costos por familia de artículos (frmComputo, frmPostes, frmAnclajes, ..., frmHormElab del Sistema Costos).
 * Acciones del formulario (como los botones del VB):
 *   calcular    recalcula totales con lo cargado (sin grabar)
 *   recalcular  aplica las fórmulas de cantidad de los materiales al cómputo ÚLTIMO (cmdRecalc)
 *   copiar      copia el cómputo BASE al ÚLTIMO (cmdBase)
 *   guardar     graba dimensiones, insumos y totales
 */
class ComputoController extends Controller
{
    public function index(string $familia)
    {
        $fam = ComputoCostos::familia($familia);
        abort_unless(auth()->user()->puedeVer($fam['acceso']), 403, 'No tiene acceso a este cómputo.');
        $busca = trim((string) request()->query('q'));
        $articulos = DB::table('articulos as a')->leftJoin('articulos_totales as t', 't.ARTICULO', '=', 'a.CODIGO')
            ->where('a.IdTipo_Articulo', $fam['tipo'])
            ->when($busca !== '', fn ($w) => $w->where(fn ($o) => $o->where('a.IDENTIFICACION', 'like', "%{$busca}%")->orWhere('a.DESCRIPCION', 'like', "%{$busca}%")))
            ->orderBy('a.IDENTIFICACION')
            ->paginate(25, ['a.CODIGO', 'a.IDENTIFICACION', 'a.DESCRIPCION', 't.VALOR_FINAL_BASE', 't.VALOR_FINAL_ULT', 't.CANTIDAD_PRODUCIDA'])->withQueryString();

        return view('costos.computo_index', ['fam' => $fam, 'articulos' => $articulos, 'familias' => $this->familiasVisibles()]);
    }

    public function edit(string $familia, int $art)
    {
        $fam = ComputoCostos::familia($familia);
        $a = $this->articulo($fam, $art);
        $d = ComputoCostos::cargar($fam, $art);
        $d['base'] = ComputoCostos::calcular($fam, $d['base'], 1);
        $d['ult'] = ComputoCostos::calcular($fam, $d['ult'], 1);

        return view('costos.computo_form', $this->datosVista($fam, $a, $d));
    }

    public function update(Request $r, string $familia, int $art)
    {
        $fam = ComputoCostos::familia($familia);
        $a = $this->articulo($fam, $art);
        $v = $r->validate([
            'accion' => ['required', Rule::in(['calcular', 'recalcular', 'copiar', 'guardar'])],
            'cp' => ['required', 'numeric', 'gt:0'],
            'precios' => ['nullable', 'boolean'],
            'c' => ['required', 'array'],
            'c.*.dims.*' => ['nullable', 'numeric'],
            'c.*.porc.*' => ['nullable', 'numeric', 'min:0'],
            'c.*.flete' => ['nullable', 'numeric', 'min:0'],
            'c.*.insumos' => ['nullable', 'array'],
            'c.*.insumos.*.material' => ['required', 'integer', Rule::exists('materiales', 'CODIGO')],
            'c.*.insumos.*.cantidad' => ['required', 'numeric'],
            'c.*.insumos.*.pcio_unit' => ['required', 'numeric'],
            'c.*.insumos.*.cant_fe' => ['nullable', 'numeric'],
            'c.*.insumos.*.metros_fe' => ['nullable', 'numeric'],
            'c.*.insumos.*.unidad' => ['nullable', 'string', 'max:3'],
        ], [], ['c.*.insumos.*.material' => 'material', 'c.*.insumos.*.cantidad' => 'cantidad', 'c.*.insumos.*.pcio_unit' => 'precio unitario', 'cp' => 'cantidad producida']);

        $cp = (float) $v['cp'];
        $d = ['cp' => $cp];
        $materiales = DB::table('materiales')->pluck('DESCRIPCION', 'CODIGO');
        foreach (['base', 'ult'] as $k) {
            $in = $r->input("c.$k", []);
            $d[$k] = [
                'dims' => array_map(fn ($x) => (float) $x, array_intersect_key($in['dims'] ?? [], $fam['dims']) + array_fill_keys(array_keys($fam['dims']), 0)),
                'porc' => array_map(fn ($x) => (float) $x, array_intersect_key($in['porc'] ?? [], ComputoCostos::PORCENTAJES) + array_fill_keys(array_keys(ComputoCostos::PORCENTAJES), 0)),
                'flete' => (float) ($in['flete'] ?? 0),
                'insumos' => array_values(array_map(fn ($i) => ['material' => (int) $i['material'], 'descripcion' => $materiales[(int) $i['material']] ?? '',
                    'cant_fe' => (float) ($i['cant_fe'] ?? 0), 'metros_fe' => (float) ($i['metros_fe'] ?? 0), 'cantidad' => (float) $i['cantidad'],
                    'unidad' => $i['unidad'] ?? null, 'pcio_unit' => (float) $i['pcio_unit'],
                    'suma_peso' => ! empty($i['suma_peso']), 'es_mo' => ! empty($i['es_mo'])], $in['insumos'] ?? [])),
            ];
        }

        $msg = null;
        switch ($v['accion']) {
            case 'copiar':
                $d['ult'] = $d['base'];
                $msg = 'Se copió el cómputo base al último. Revisalo y grabá.';
                break;
            case 'recalcular':
                $d['ult'] = ComputoCostos::recalcular($fam, $d['ult'], $cp, $r->boolean('precios'));
                $msg = 'Se recalculó el cómputo último con las fórmulas de los materiales' . ($r->boolean('precios') ? ' y los precios actuales' : '') . '. Revisalo y grabá.';
                break;
        }
        $d['base'] = ComputoCostos::calcular($fam, $d['base'], 1);
        if ($v['accion'] !== 'recalcular') {
            $d['ult'] = ComputoCostos::calcular($fam, $d['ult'], 1);
        }

        if ($v['accion'] === 'guardar') {
            abort_unless(auth()->user()->puedeModificar($fam['acceso']), 403, 'No tiene permiso de modificación en este cómputo.');
            ComputoCostos::guardar($fam, $art, $d, $cp);

            return redirect()->route('cos-computo.edit', [$familia, $art])->with('ok', "Cómputo de {$a->IDENTIFICACION} grabado. Valor final último: $ " . number_format($d['ult']['totales']['VALOR_FINAL'], 2, ',', '.'));
        }

        return view('costos.computo_form', $this->datosVista($fam, $a, $d) + ['aviso' => $msg ?? 'Totales calculados (sin grabar).']);
    }

    public function imprimir(string $familia, int $art)
    {
        $fam = ComputoCostos::familia($familia);
        $a = $this->articulo($fam, $art);
        $d = ComputoCostos::cargar($fam, $art);
        $d['base'] = ComputoCostos::calcular($fam, $d['base'], 1);
        $d['ult'] = ComputoCostos::calcular($fam, $d['ult'], 1);

        return view('costos.computo_print', ['fam' => $fam, 'a' => $a, 'd' => $d]);
    }

    // ------------------------------------------------------------------

    private function articulo(array $fam, int $art): object
    {
        abort_unless(auth()->user()->puedeVer($fam['acceso']), 403, 'No tiene acceso a este cómputo.');

        return DB::table('articulos')->where('CODIGO', $art)->where('IdTipo_Articulo', $fam['tipo'])->first() ?? abort(404);
    }

    private function familiasVisibles(): array
    {
        return collect(ComputoCostos::FAMILIAS)->filter(fn ($f) => auth()->user()->puedeVer($f[5]))->map(fn ($f) => $f[0])->all();
    }

    private function datosVista(array $fam, object $a, array $d): array
    {
        return [
            'fam' => $fam, 'a' => $a, 'd' => $d, 'familias' => $this->familiasVisibles(),
            'materiales' => DB::table('materiales')->orderBy('DESCRIPCION')->get(['CODIGO', 'DESCRIPCION', 'IdUnidad', 'Pcio_Costo']),
            'unidades' => DB::table('unidades')->orderBy('IdUnidad')->pluck('IdUnidad'),
            'costoMO' => (float) DB::table('articulos_tipos')->where('IdTipo_Articulo', $fam['tipo'])->value('Costo_MObra'),
            'materialMO' => DB::table('materiales')->where('DESCRIPCION', 'MANO DE OBRA')->value('CODIGO'),
            'modifica' => auth()->user()->puedeModificar($fam['acceso']),
        ];
    }
}
