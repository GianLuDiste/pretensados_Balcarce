<?php

namespace App\Http\Controllers\Produccion;

use App\Http\Controllers\Controller;
use App\Services\Stock;
use Illuminate\Http\Request;
use Illuminate\Support\Facades\DB;
use Illuminate\Validation\Rule;

/**
 * Stock de artículos:
 *   ajustes()     Stocks.frm   – grilla de todos los artículos con stock inicial, actual y contado (estiba)
 *   movimiento()  MovStock.frm – ingreso / egreso de un artículo por motivo (baja por rotura, ensayo, ajuste...)
 *   entrega()     pantalla nueva pedida en el relevamiento: salida de mercadería de varios artículos a la vez
 */
class StockArticuloController extends Controller
{
    /** "Consulta Stocks" del VB: artículos con su stock y tipo. */
    public static function consultaStocks()
    {
        return DB::table('articulos as a')
            ->leftJoin('stocks as s', 's.ARTICULO', '=', 'a.CODIGO')
            ->leftJoin('tipos de articulo as t', 't.CODIGO', '=', 'a.TIPO')
            ->orderBy('a.IDENTIFICACION')
            ->select('a.CODIGO', 'a.IDENTIFICACION', 'a.DESCRIPCION', 'a.COSTO', 't.DESCRIPCION as TIPO',
                DB::raw('COALESCE(s.`STOCK-INI`, 0) as INI'), DB::raw('COALESCE(s.`STOCK-ACT`, 0) as ACT'));
    }

    // ------------------------------------------------------------------ Ajustes (Stocks.frm)

    public function ajustes()
    {
        return view('produccion.ajustes', ['articulos' => self::consultaStocks()->get()]);
    }

    public function grabarAjustes(Request $r)
    {
        $this->grilla($r);
        $d = $r->validate([
            'fecha'          => ['required', 'date'],
            'obs_general'    => ['nullable', 'string', 'max:255'],
            'items'          => ['required', 'array'],
            'items.*.ini'    => ['required', 'numeric'],
            'items.*.act'    => ['required', 'numeric'],
            'items.*.nuevo'  => ['required', 'numeric', 'min:0'],
            'items.*.obs'    => ['nullable', 'string', 'max:255'],
        ], [], ['items.*.nuevo' => 'stock contado', 'fecha' => 'fecha de ajuste']);

        $actuales = self::consultaStocks()->get()->keyBy('CODIGO');
        $n = 0;
        foreach ($d['items'] as $art => $it) {
            $art = (int) $art;
            if (! isset($actuales[$art])) continue;
            $a = $actuales[$art];
            // Solo se graban los artículos que cambiaron (el VB regrababa la grilla completa)
            if ((float) $it['nuevo'] == (float) $a->ACT && (float) $it['ini'] == (float) $a->INI) continue;
            $obs = $it['obs'] ?: ($d['obs_general'] ?? null);
            Stock::fijarArticulo($art, (float) $it['ini'], (float) $a->ACT, (float) $it['nuevo'], $d['fecha'], $obs);
            $n++;
        }

        return redirect()->route('pro-ajustes-stock.index')
            ->with('ok', $n ? "Se ajustó el stock de {$n} artículo(s)." : 'No había cambios para grabar.');
    }

    /** cmdPrint de Stocks.frm: stock valorizado con los costos de la lista activa. */
    public function imprimirAjustes()
    {
        $filas = self::consultaStocks()->get()->filter(fn ($a) => (float) $a->ACT != 0);

        return view('produccion.stock_print', ['filas' => $filas]);
    }

    // ------------------------------------------------------------------ Movimientos (MovStock.frm)

    public function movimiento(Request $r)
    {
        $art = $r->filled('articulo') ? DB::table('articulos')->where('CODIGO', (int) $r->articulo)->first() : null;

        return view('produccion.movimiento', [
            'articulos' => DB::table('articulos')->orderBy('IDENTIFICACION')->get(['CODIGO', 'IDENTIFICACION', 'DESCRIPCION']),
            'motivos'   => DB::table('motivos_stock')->where('Visible', 'S')->where('IdMotivo', '!=', 'D')->orderBy('Descripcion')->get(),
            'turnos'    => DB::table('turnos')->orderBy('DESCRIPCION')->get(),
            'art'       => $art,
            'stock'     => $art ? Stock::stockArticulo($art->CODIGO) : null,
            'costo'     => $art ? $this->costoActivo($art->CODIGO) : null,
            'tipo'      => $art ? DB::table('articulos_tipos')->where('IdTipo_Articulo', $art->IdTipo_Articulo)->value('Descripcion') : null,
            'ultimos'   => DB::table('stock_art_mov as m')->join('articulos as a', 'a.CODIGO', '=', 'm.ARTICULO')
                ->leftJoin('motivos_stock as mo', 'mo.IdMotivo', '=', 'm.TIPO_MOV')
                ->whereNotIn('m.TIPO_MOV', ['P', 'R'])
                ->orderByDesc('m.FECHA')->limit(15)
                ->get(['m.*', 'a.IDENTIFICACION', 'mo.Descripcion as MOTIVO']),
        ]);
    }

    public function grabarMovimiento(Request $r)
    {
        $d = $r->validate([
            'articulo' => ['required', 'integer', Rule::exists('articulos', 'CODIGO')],
            'sentido'  => ['required', Rule::in(['E', 'S'])],
            'cantidad' => ['required', 'numeric', 'gt:0'],
            'fecha'    => ['required', 'date'],
            'motivo'   => ['required', Rule::exists('motivos_stock', 'IdMotivo')->where('Visible', 'S')],
            'turno'    => ['nullable', Rule::exists('turnos', 'CODIGO')],
            'costo'    => ['nullable', 'numeric'],
            'obs'      => ['nullable', 'string', 'max:255'],
        ], [], ['sentido' => 'ingreso / egreso']);

        // Combo3 del VB: el turno solo aplica a "Baja por rotura"
        $turno = $d['motivo'] === 'B' ? ($d['turno'] ?? null) : null;
        $cant = $d['sentido'] === 'E' ? (float) $d['cantidad'] : -(float) $d['cantidad'];
        $hay = Stock::moverArticulo((int) $d['articulo'], $cant, $d['fecha'], $d['motivo'], [
            'ajuste' => true, 'turno' => $turno, 'costo' => $d['costo'] ?? 0, 'obs' => $d['obs'] ?? null,
        ]);

        $iden = DB::table('articulos')->where('CODIGO', $d['articulo'])->value('IDENTIFICACION');

        return redirect()->route('pro-movimientos.index')
            ->with('ok', ($cant > 0 ? 'Ingreso' : 'Egreso') . " de {$d['cantidad']} × {$iden} registrado. Stock actual: " . (0 + $hay) . '.');
    }

    // ------------------------------------------------------------------ Entrega de mercadería (pantalla nueva)

    public function entrega()
    {
        return view('produccion.entrega', [
            'articulos' => self::consultaStocks()->get(),
            'entregas'  => DB::table('stock_art_mov as m')->join('articulos as a', 'a.CODIGO', '=', 'm.ARTICULO')
                ->where('m.TIPO_MOV', 'M')->orderByDesc('m.FECHA')->limit(20)
                ->get(['m.FECHA', 'm.CANTIDAD', 'm.Observaciones', 'a.IDENTIFICACION', 'a.DESCRIPCION']),
        ]);
    }

    public function grabarEntrega(Request $r)
    {
        $d = $r->validate([
            'fecha'            => ['required', 'date'],
            'destino'          => ['required', 'string', 'max:150'],
            'obs'              => ['nullable', 'string', 'max:100'],
            'items'            => ['required', 'array', 'min:1'],
            'items.*.articulo' => ['required', 'integer', Rule::exists('articulos', 'CODIGO')],
            'items.*.cantidad' => ['required', 'numeric', 'gt:0'],
        ], ['items.required' => 'Agregá al menos un artículo.'], ['destino' => 'entregado a', 'items.*.cantidad' => 'cantidad']);

        $obs = trim($d['destino'] . (! empty($d['obs']) ? ' – ' . $d['obs'] : ''));
        foreach ($d['items'] as $it) {
            Stock::moverArticulo((int) $it['articulo'], -(float) $it['cantidad'], $d['fecha'], 'M', [
                'costo' => $this->costoActivo((int) $it['articulo']), 'obs' => mb_substr($obs, 0, 255),
            ]);
        }

        return redirect()->route('pro-entregas.index')->with('ok', 'Entrega registrada: ' . count($d['items']) . ' artículo(s) descontados del stock.');
    }

    private function costoActivo(int $art): float
    {
        return (float) DB::table('costos items')->where('LISTA', Stock::listaActiva())->where('ARTICULO', $art)->value('COSTO');
    }
}
