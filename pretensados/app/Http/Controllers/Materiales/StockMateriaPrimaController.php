<?php

namespace App\Http\Controllers\Materiales;

use App\Http\Controllers\Controller;
use App\Services\Stock;
use Illuminate\Http\Request;
use Illuminate\Support\Facades\DB;

/** Ajustes de stock de materias primas (StockMP.frm): se carga la cantidad contada y se registra la diferencia (tipo A). */
class StockMateriaPrimaController extends Controller
{
    /** "Consulta Stock MP" del VB. */
    public static function consulta()
    {
        return DB::table('materiales as m')->leftJoin('stock_mp as s', 's.MATERIAL', '=', 'm.CODIGO')
            ->leftJoin('tipos de material as t', 't.CODIGO', '=', 'm.TIPO')
            ->orderBy('m.DESCRIPCION')
            ->select('m.CODIGO', 'm.DESCRIPCION', 't.DESCRIPCION as TIPO', DB::raw('COALESCE(s.IDUNIDAD, m.IdUnidad) as IdUnidad'),
                DB::raw('COALESCE(s.CANTIDAD, 0) as CANT'), DB::raw('COALESCE(m.Pcio_Costo, 0) as COSTO'), 's.FECHA');
    }

    public function index()
    {
        return view('materiales.ajustes', ['materiales' => self::consulta()->get()]);
    }

    public function store(Request $r)
    {
        $this->grilla($r);
        $d = $r->validate([
            'fecha'         => ['required', 'date'],
            'obs_general'   => ['nullable', 'string', 'max:255'],
            'items'         => ['required', 'array'],
            'items.*.nuevo' => ['required', 'numeric', 'min:0'],
            'items.*.obs'   => ['nullable', 'string', 'max:255'],
        ], [], ['items.*.nuevo' => 'cantidad contada', 'fecha' => 'fecha de ajuste']);

        $actual = self::consulta()->get()->keyBy('CODIGO');
        $n = 0;
        foreach ($d['items'] as $mat => $it) {
            $m = $actual[(int) $mat] ?? null;
            if (! $m || (float) $it['nuevo'] == (float) $m->CANT) continue;
            Stock::fijarMaterial((int) $mat, $m->IdUnidad, (float) $m->CANT, (float) $it['nuevo'], $d['fecha'], ($it['obs'] ?? null) ?: ($d['obs_general'] ?? null));
            $n++;
        }

        return redirect()->route('mat-ajustes-stock.index')->with('ok', $n ? "Se ajustó el stock de {$n} material(es)." : 'No había cambios para grabar.');
    }

    /** cmdPrint del VB (reporte StockMP): stock valorizado al costo. */
    public function imprimir()
    {
        return view('materiales.stock_print', ['filas' => self::consulta()->get()]);
    }
}
