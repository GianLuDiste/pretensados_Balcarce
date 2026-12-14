<?php

namespace App\Http\Controllers\Costos;

use App\Http\Controllers\Controller;
use App\Support\Formula;
use Illuminate\Http\Request;
use Illuminate\Support\Facades\DB;
use Illuminate\Validation\Rule;

/**
 * Sistema Costos – pantallas de configuración:
 *   clasificar()  frmClasArt.frm  – asigna el tipo de costeo (ARTICULOS_TIPOS) a los artículos
 *   manoObra()    frmCostoMO.frm  – costo de mano de obra por tipo de artículo
 *   global()      frmMenu.cmog    – mismo costo de mano de obra para todos los accesorios (todos los tipos salvo Columnas)
 *   material()    frmMaterial.frm – materiales e insumos con sus fórmulas de cantidad y precio por familia
 */
class CostosController extends Controller
{
    /** Columnas de fórmulas de MATERIALES agrupadas por familia: [familia => [cantidad, precio|null]]. */
    public const FORMULAS = [
        'Columnas' => ['Formula_Costo', null], 'Columnas Doble T-9' => ['Formula_Costo_DT9', null], 'Columnas Doble T-10' => ['Formula_Costo_DT10', null],
        'Módulos' => ['Formula_Costo_Modulos', null], 'Placas y cenefas' => ['Formula_Costo_Cenefas', 'Formula_Pcio_Cenefas'],
        'Tapas de módulos' => ['Formula_Costo_TapaMod', 'Formula_Pcio_TapaMod'], 'Crucetas de retención' => ['Formula_Costo_CrucRet', 'Formula_Pcio_CrucRet'],
        'Vínculos' => ['Formula_Costo_Vinculos', 'Formula_Pcio_Vinculos'], 'Ménsulas' => ['Formula_Costo_Mensulas', 'Formula_Pcio_Mensulas'],
        'Barrales' => ['Formula_Costo_Barrales', null], 'Dados' => ['Formula_Costo_Dados', 'Formula_Pcio_Dados'],
        'Plataformas' => ['Formula_Costo_Plataf', 'Formula_Pcio_Plataf'], 'Anclajes' => ['Formula_Costo_Anclajes', 'Formula_Pcio_Anclajes'],
        'Bases' => ['Formula_Costo_Bases', 'Formula_Pcio_Bases'], 'Lajas' => ['Formula_Costo_Lajas', 'Formula_Pcio_Lajas'],
        'Mojones' => ['Formula_Costo_Mojones', 'Formula_Pcio_Mojones'], 'Pilares' => ['Formula_Costo_Pilares', 'Formula_Pcio_Pilares'],
        'Postes' => ['Formula_Costo_Postes', 'Formula_Pcio_Postes'], 'Vigas' => ['Formula_Costo_Vigas', 'Formula_Pcio_Vigas'],
        'Perfiles' => ['Formula_Costo_Perfil', 'Formula_Pcio_Perfil'], 'Vigas puente' => ['Formula_Costo_VigasPte', 'Formula_Pcio_VigasPte'],
        'Hormigón elaborado' => ['Formula_Costo_Hormigon', 'Formula_Pcio_Hormigon'],
    ];

    // ------------------------------------------------------------------ Clasificar artículos

    public function clasificar(Request $r)
    {
        $tipo = $r->validate(['tipo' => ['nullable', 'integer']])['tipo'] ?? null;

        return view('costos.clasificar', [
            'tipos' => DB::table('articulos_tipos')->orderBy('Descripcion')->get(),
            'tipo' => $tipo,
            'articulos' => DB::table('articulos as a')->leftJoin('articulos_tipos as t', 't.IdTipo_Articulo', '=', 'a.IdTipo_Articulo')
                ->orderBy('a.IDENTIFICACION')->get(['a.CODIGO', 'a.IDENTIFICACION', 'a.DESCRIPCION', 'a.IdTipo_Articulo', 't.Descripcion as TIPO']),
        ]);
    }

    /** cmdOK_Click: los marcados pasan al tipo (con su "producto elaborado"); los desmarcados que eran de ese tipo quedan sin tipo. */
    public function grabarClasificacion(Request $r)
    {
        $this->grilla($r, 'articulos');
        $d = $r->validate(['tipo' => ['required', 'integer', Rule::exists('articulos_tipos', 'IdTipo_Articulo')], 'articulos' => ['nullable', 'array'], 'articulos.*' => ['integer']]);
        $tipo = DB::table('articulos_tipos')->where('IdTipo_Articulo', $d['tipo'])->first();
        $sel = array_map('intval', $d['articulos'] ?? []);
        $quitados = DB::table('articulos')->where('IdTipo_Articulo', $tipo->IdTipo_Articulo)->whereNotIn('CODIGO', $sel ?: [0])->update(['IdTipo_Articulo' => null, 'Prod_Elaborado' => 'N']);
        $puestos = $sel ? DB::table('articulos')->whereIn('CODIGO', $sel)->update(['IdTipo_Articulo' => $tipo->IdTipo_Articulo, 'Prod_Elaborado' => $tipo->Prod_Elaborado ?: 'N']) : 0;

        return redirect()->route('cos-clasificar.index', ['tipo' => $tipo->IdTipo_Articulo])
            ->with('ok', count($sel) . " artículo(s) clasificados como «{$tipo->Descripcion}»" . ($quitados ? "; {$quitados} quedaron sin tipo." : '.'));
    }

    // ------------------------------------------------------------------ Mano de obra

    public function manoObra()
    {
        return view('costos.mano_obra', ['tipos' => DB::table('articulos_tipos')->orderBy('Descripcion')->get()]);
    }

    public function grabarManoObra(Request $r)
    {
        $d = $r->validate(['costo' => ['required', 'array'], 'costo.*' => ['required', 'numeric', 'min:0']], [], ['costo.*' => 'costo de mano de obra']);
        foreach ($d['costo'] as $tipo => $c) {
            DB::table('articulos_tipos')->where('IdTipo_Articulo', (int) $tipo)->update(['Costo_MObra' => (float) $c]);
        }

        return redirect()->route('cos-mano-obra.index')->with('ok', 'Costos de mano de obra actualizados.');
    }

    public function global()
    {
        return view('costos.mano_obra_global', [
            'actual' => DB::table('articulos_tipos')->where('IdTipo_Articulo', '!=', 1)->groupBy('Costo_MObra')->selectRaw('Costo_MObra, COUNT(*) n')->get(),
        ]);
    }

    public function grabarGlobal(Request $r)
    {
        $d = $r->validate(['valor' => ['required', 'numeric', 'min:0']], [], ['valor' => 'valor de la hora de mano de obra']);
        $n = DB::table('articulos_tipos')->where('IdTipo_Articulo', '!=', 1)->update(['Costo_MObra' => (float) $d['valor']]);

        return redirect()->route('cos-mano-obra-global.index')->with('ok', "Se aplicó $ {$d['valor']} a {$n} tipos de accesorios.");
    }

    // ------------------------------------------------------------------ Materiales e insumos (frmMaterial)

    public function materiales(Request $r)
    {
        $q = DB::table('materiales')->when($r->filled('q'), fn ($w) => $w->where('DESCRIPCION', 'like', '%' . $r->q . '%'))->orderBy('DESCRIPCION');

        return view('costos.materiales_index', ['materiales' => $q->paginate(25, ['CODIGO', 'DESCRIPCION', 'IdUnidad', 'Pcio_Costo'])->withQueryString()]);
    }

    public function material(?int $id = null)
    {
        $m = $id ? (DB::table('materiales')->where('CODIGO', $id)->first() ?? abort(404)) : null;

        return view('costos.material_form', ['m' => $m, 'formulas' => self::FORMULAS,
            'variables' => DB::table('costos_formula_items')->orderBy('Descripcion')->pluck('Descripcion'),
            'unidades' => DB::table('unidades')->orderBy('IdUnidad')->pluck('Descripcion', 'IdUnidad')]);
    }

    public function grabarMaterial(Request $r, ?int $id = null)
    {
        $cols = collect(self::FORMULAS)->flatten()->filter()->values();
        $reglas = ['descripcion' => ['required', 'string', 'max:50', Rule::unique('materiales', 'DESCRIPCION')->ignore($id, 'CODIGO')],
            'unidad' => ['nullable', Rule::exists('unidades', 'IdUnidad')], 'precio' => ['nullable', 'numeric', 'min:0']];
        foreach ($cols as $c) $reglas["f.$c"] = ['nullable', 'string', 'max:' . (str_contains($c, 'Modulos') || str_contains($c, 'Cenefas') || str_contains($c, 'TapaMod') || str_contains($c, 'CrucRet') || str_contains($c, 'Vinculos') || str_contains($c, 'Mensulas') || str_contains($c, 'Barrales') || str_contains($c, 'Dados') || str_contains($c, 'Plataf') || str_contains($c, 'DT') || $c === 'Formula_Costo' ? 100 : 50)];
        $r->merge(['descripcion' => mb_strtoupper(trim((string) $r->descripcion))]);
        $d = $r->validate($reglas, ['descripcion.unique' => 'Ya existe un material con esa descripción.'], ['descripcion' => 'descripción']);

        // Valida cada fórmula con todas las variables en 1 (el VB recién fallaba al calcular)
        $vars = DB::table('costos_formula_items')->pluck('Descripcion')->mapWithKeys(fn ($v) => [$v => 1])->all();
        $errores = [];
        $datos = ['DESCRIPCION' => $d['descripcion'], 'IdUnidad' => $d['unidad'] ?? null, 'Pcio_Costo' => $d['precio'] ?? null];
        foreach ($cols as $c) {
            $f = strtoupper(trim((string) ($d['f'][$c] ?? '')));
            if ($f !== '' && Formula::evaluar($f, $vars) === null) $errores["f.$c"] = "La fórmula «{$f}» no es válida (revisá variables, operadores y paréntesis).";
            $datos[$c] = $f !== '' ? $f : null;
        }
        if ($errores) return back()->withInput()->withErrors($errores);

        if ($id) {
            DB::table('materiales')->where('CODIGO', $id)->update($datos);
        } else {
            $id = DB::table('materiales')->insertGetId($datos + ['TIPO' => 0, 'COSTO' => 0], 'CODIGO');
        }

        return redirect()->route('cos-materiales.edit', $id)->with('ok', "Material «{$d['descripcion']}» grabado.");
    }

    /** VerifInteg(): no se borra un material que forma parte de algún artículo. */
    public function borrarMaterial(int $id)
    {
        if (DB::table('articulos_insumos')->where('MATERIAL', $id)->exists() || DB::table('articulos_insumos_ult')->where('MATERIAL', $id)->exists()) {
            return back()->withErrors(['m' => 'El material forma parte de algún artículo. No puede eliminarse.']);
        }
        foreach (['stock_mp_mov' => 'MATERIAL', 'remitos prv items' => 'MATERIAL'] as $t => $c) {
            if (DB::table($t)->where($c, $id)->exists()) return back()->withErrors(['m' => "El material tiene movimientos en {$t}. No puede eliminarse."]);
        }
        DB::table('materiales')->where('CODIGO', $id)->delete();

        return redirect()->route('cos-materiales.index')->with('ok', 'Material eliminado.');
    }
}
