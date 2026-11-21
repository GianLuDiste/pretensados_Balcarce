<?php

namespace App\Http\Controllers;

use App\Services\Stock;
use Illuminate\Http\Request;
use Illuminate\Support\Facades\DB;
use Illuminate\Validation\Rule;

/**
 * Obras (fuera de producción):
 *   costoMo()     ObrasCostoMO.frm – costo de la hora de mano de obra (OBRAS_COSTO_MO, un solo registro)
 *   cargaMo()     ObrasMO.frm      – horas por empleado en una obra y fecha (OBRAS_DETALLE_MO)
 *   remitos*()    RemObra.frm      – remitos de artículos y materiales enviados a la obra (REMITOS_OBRAS + ITEMS);
 *                                    descuentan stock con movimientos tipo O (IdRem_Obra)
 */
class ObraController extends Controller
{
    // ------------------------------------------------------------------ Costo de mano de obra

    public function costoMo()
    {
        return view('obras.costo_mo', ['costo' => DB::table('obras_costo_mo')->value('Costo_hora')]);
    }

    public function grabarCostoMo(Request $r)
    {
        $d = $r->validate(['costo' => ['required', 'numeric', 'min:0']], [], ['costo' => 'costo por hora']);
        DB::table('obras_costo_mo')->exists()
            ? DB::table('obras_costo_mo')->update(['Costo_hora' => $d['costo']])
            : DB::table('obras_costo_mo')->insert(['Costo_hora' => $d['costo']]);

        return redirect()->route('obr-costo-mo.index')->with('ok', 'Costo de la hora de mano de obra actualizado.');
    }

    // ------------------------------------------------------------------ Carga de mano de obra

    public function cargaMo(Request $r)
    {
        $f = $r->validate(['obra' => ['nullable', 'integer'], 'fecha' => ['nullable', 'date']]);
        $obra = $f['obra'] ?? null;
        $fecha = $f['fecha'] ?? now()->toDateString();

        return view('obras.carga_mo', [
            'obras' => DB::table('obras')->orderByDesc('IdObra')->get(),
            'obra' => $obra, 'fecha' => $fecha,
            'filas' => $obra ? DB::table('obras_detalle_mo')->where('IdObra', $obra)->whereDate('Fecha', $fecha)->get() : collect(),
            'empleados' => DB::table('empleados')->where(fn ($q) => $q->whereNull('BAJA')->orWhere('BAJA', '!=', 'S'))->orderBy('DESCRIPCION')->pluck('DESCRIPCION', 'CODIGO'),
            'costoHora' => (float) DB::table('obras_costo_mo')->value('Costo_hora'),
        ]);
    }

    public function grabarCargaMo(Request $r)
    {
        $d = $r->validate([
            'obra' => ['required', 'integer', Rule::exists('obras', 'IdObra')], 'fecha' => ['required', 'date'],
            'items' => ['nullable', 'array'], 'items.*.empleado' => ['required', 'integer', Rule::exists('empleados', 'CODIGO')],
            'items.*.horas' => ['required', 'numeric', 'gt:0'], 'items.*.costo' => ['required', 'numeric', 'min:0'],
        ], [], ['items.*.empleado' => 'empleado', 'items.*.horas' => 'horas', 'items.*.costo' => 'costo por hora']);
        $filas = collect($d['items'] ?? [])->map(fn ($i) => ['IdObra' => $d['obra'], 'Fecha' => $d['fecha'], 'IdEmpleado' => $i['empleado'],
            'Cant_hs' => (float) $i['horas'], 'Costo_hora' => (float) $i['costo'], 'Costo_total' => round($i['horas'] * $i['costo'], 2)])->values()->all();
        DB::table('obras_detalle_mo')->where('IdObra', $d['obra'])->whereDate('Fecha', $d['fecha'])->delete();
        if ($filas) DB::table('obras_detalle_mo')->insert($filas);

        return redirect()->route('obr-carga-mo.index', ['obra' => $d['obra'], 'fecha' => $d['fecha']])->with('ok', 'Mano de obra grabada (' . count($filas) . ' empleado(s)).');
    }

    // ------------------------------------------------------------------ Remitos por obra

    public function remitos(Request $r)
    {
        $obra = $r->validate(['obra' => ['nullable', 'integer']])['obra'] ?? null;
        $remitos = DB::table('remitos_obras as r')->leftJoin('obras as o', 'o.IdObra', '=', 'r.IdObra')
            ->when($obra, fn ($q, $v) => $q->where('r.IdObra', $v))->orderByDesc('r.IdRemito')
            ->select('r.*', 'o.Descripcion as OBRA')->paginate(25)->withQueryString();

        return view('obras.remitos_index', ['remitos' => $remitos, 'obras' => DB::table('obras')->orderByDesc('IdObra')->pluck('Descripcion', 'IdObra')]);
    }

    public function remito(?int $nro = null)
    {
        $rem = $nro ? (DB::table('remitos_obras')->where('IdRemito', $nro)->first() ?? abort(404)) : null;

        return view('obras.remito_form', [
            'rem' => $rem,
            'items' => $nro ? DB::table('remitos_obras_items')->where('IdRemito', $nro)->get() : collect(),
            'obras' => DB::table('obras')->where('Estado', 'I')->orWhere('IdObra', $rem?->IdObra)->orderByDesc('IdObra')->pluck('Descripcion', 'IdObra'),
            'transportistas' => DB::table('transportistas')->orderBy('RAZON-SOCIAL')->pluck('RAZON-SOCIAL', 'CODIGO'),
            'articulos' => DB::table('articulos')->orderBy('IDENTIFICACION')->get(['CODIGO', 'IDENTIFICACION', 'COSTO']),
            'materiales' => DB::table('materiales')->orderBy('DESCRIPCION')->get(['CODIGO', 'DESCRIPCION', 'Pcio_Costo']),
        ]);
    }

    public function grabarRemito(Request $r, ?int $nro = null)
    {
        $d = $r->validate([
            'obra' => ['required', 'integer', Rule::exists('obras', 'IdObra')], 'fecha' => ['required', 'date'], 'bultos' => ['nullable', 'integer', 'min:0'],
            'transportista' => ['nullable', 'integer', Rule::exists('transportistas', 'CODIGO')], 'chofer' => ['nullable', 'string', 'max:50'], 'patente' => ['nullable', 'string', 'max:50'],
            'items' => ['required', 'array', 'min:1'], 'items.*.tipo' => ['required', Rule::in(['A', 'M'])], 'items.*.codigo' => ['required', 'integer'],
            'items.*.cantidad' => ['required', 'numeric', 'gt:0'], 'items.*.precio' => ['nullable', 'numeric', 'min:0'],
        ], ['items.required' => 'Cargá al menos un artículo o material.'], ['items.*.cantidad' => 'cantidad']);

        $cab = ['Fecha' => $d['fecha'], 'IdObra' => $d['obra'], 'Bultos' => $d['bultos'] ?? 0, 'TRANSPORTISTA' => $d['transportista'] ?? null,
            'CHOFER' => $d['chofer'] ?? null, 'PATENTE' => $d['patente'] ?? null, 'ESTADO' => 'P', 'NO-FACTURAR' => 'F',
            'IMP-TOTAL' => round(collect($d['items'])->sum(fn ($i) => $i['cantidad'] * ($i['precio'] ?? 0)), 2)];
        if ($nro) {
            DB::table('remitos_obras')->where('IdRemito', $nro)->exists() || abort(404);
            $this->revertirRemito($nro);
            DB::table('remitos_obras')->where('IdRemito', $nro)->update($cab);
        } else {
            DB::table('contador_rem_obras')->increment('ULTIMO');
            $nro = (int) DB::table('contador_rem_obras')->value('ULTIMO');
            DB::table('remitos_obras')->insert(['IdRemito' => $nro, 'Numero' => $nro] + $cab);
        }
        foreach ($d['items'] as $i) {
            $esArt = $i['tipo'] === 'A';
            DB::table('remitos_obras_items')->insert(['IdRemito' => $nro, 'Tipo_mat' => $i['tipo'], 'Articulo' => $esArt ? $i['codigo'] : 0, 'Material' => $esArt ? 0 : $i['codigo'],
                'CANTIDAD' => $i['cantidad'], 'NRO-OC' => 0, 'IMP-UNIT' => $i['precio'] ?? 0, 'IMP-TOTAL' => round($i['cantidad'] * ($i['precio'] ?? 0), 2),
                'Cant_original' => 0, 'Cant_devuelta' => 0]);
            if ($esArt) {
                Stock::moverArticulo((int) $i['codigo'], -(float) $i['cantidad'], $d['fecha'], 'O', ['rem_obra' => $nro, 'sin_negativo' => true]);
            } else {
                Stock::moverMaterial((int) $i['codigo'], DB::table('materiales')->where('CODIGO', $i['codigo'])->value('IdUnidad'), -(float) $i['cantidad'], $d['fecha'], 'O', ['rem_obra' => $nro, 'sin_negativo' => true]);
            }
        }

        return redirect()->route('obr-remitos.edit', $nro)->with('ok', "Remito de obra Nº {$nro} grabado; se descontó el stock.");
    }

    public function borrarRemito(int $nro)
    {
        DB::table('remitos_obras')->where('IdRemito', $nro)->exists() || abort(404);
        $this->revertirRemito($nro);
        DB::table('remitos_obras')->where('IdRemito', $nro)->delete();

        return redirect()->route('obr-remitos.index')->with('ok', "Remito de obra Nº {$nro} eliminado; volvió el stock.");
    }

    private function revertirRemito(int $nro): void
    {
        foreach (DB::table('stock_art_mov')->where('IdRem_Obra', $nro)->where('TIPO_MOV', 'O')->get() as $m) {
            DB::table('stocks')->where('ARTICULO', $m->ARTICULO)->increment('STOCK-ACT', abs((float) $m->CANTIDAD));
            DB::table('stock_art')->where('ARTICULO', $m->ARTICULO)->increment('CANTIDAD', abs((float) $m->CANTIDAD));
        }
        foreach (DB::table('stock_mp_mov')->where('IdRem_Obra', $nro)->where('TIPO_MOV', 'O')->get() as $m) {
            DB::table('stock_mp')->where('MATERIAL', $m->MATERIAL)->increment('CANTIDAD', abs((float) $m->CANTIDAD));
        }
        DB::table('stock_art_mov')->where('IdRem_Obra', $nro)->where('TIPO_MOV', 'O')->delete();
        DB::table('stock_mp_mov')->where('IdRem_Obra', $nro)->where('TIPO_MOV', 'O')->delete();
        DB::table('remitos_obras_items')->where('IdRemito', $nro)->delete();
    }
}
