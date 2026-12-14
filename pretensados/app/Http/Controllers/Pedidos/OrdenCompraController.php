<?php

namespace App\Http\Controllers\Pedidos;

use App\Http\Controllers\Controller;
use App\Models\Cliente;
use App\Models\Cotizacion;
use Illuminate\Http\Request;
use Illuminate\Support\Collection;
use Illuminate\Support\Facades\DB;
use Illuminate\Validation\Rule;

/**
 * Pedidos de clientes (en el VB "órdenes de compra": OrdenC.frm + OCVtos.frm + OCAjuste.frm + la consulta BusqOC.frm).
 * Una sola pantalla: con nivel M se modifica, con nivel C solo se consulta.
 *   ORDENES COMPRA   cabecera (Nº interno por CONTADOR OC, NUMERO = Nº de pedido del cliente, estado P / EP / ET)
 *   OC VTOS          renglones: artículo, destino (ciudad), fecha de entrega, cantidad, precio, cantidad entregada
 *   OC ITEMS         totalizado por artículo ("OC Items Totalizados" del VB), lo usan remitos e informes
 * Novedad pedida en el relevamiento: el pedido se genera desde la cotización, con el Nº y la fecha del pedido del cliente,
 * y queda vinculada a la cotización (Nro_Cotizacion / Version_Cotizacion).
 * A diferencia del VB, al modificar se conservan los ID de los renglones (los remitos los referencian en IdItem_OC).
 */
class OrdenCompraController extends Controller
{
    public const ESTADOS = ['P' => 'Pendiente', 'EP' => 'Entregada parcialmente', 'ET' => 'Totalmente entregada'];
    private const FILTROS = 'filtros.ped-oc';

    /** Pedidos generados desde una cotización (para marcarla en la cotización). */
    public static function deCotizacion(int $nro, int $ver): Collection
    {
        return DB::table('ordenes compra')->where('Nro_Cotizacion', $nro)->where('Version_Cotizacion', $ver)
            ->orderBy('NRO-INT')->get(['NRO-INT', 'NUMERO', 'FECHA']);
    }

    public function index(Request $r)
    {
        $r->session()->put(self::FILTROS, $r->query());

        return view('pedidos.oc_index', $this->listado($r));
    }

    public function create()
    {
        return view('pedidos.oc_form', $this->datosVista(null, collect(), null));
    }

    /** Genera el pedido a partir de una cotización: cliente, forma de pago y renglones de la cotización. */
    public function desdeCotizacion(int $nro, int $ver)
    {
        $c = Cotizacion::buscar($nro, $ver)->load('cliente');
        if ($msg = Cliente::motivoSinOperaciones($c->IdCliente)) {
            return redirect()->route('cotizaciones.edit', [$nro, $ver])->withErrors(['cliente' => $msg]);
        }
        $renglones = $c->items()->get()->map(fn ($i) => (object) [
            'ID' => null, 'ARTICULO' => $i->Articulo, 'DESTINO' => $c->cliente?->LOCALIDAD, 'FEC-VTO' => null,
            'CANTIDAD' => $i->Cantidad, 'IMP-UNIT' => $i->Pcio_unit, 'CANT-ENT' => 0,
        ]);
        $oc = (object) ['NRO-INT' => null, 'CLIENTE' => $c->IdCliente, 'FORMA-PAGO' => $c->IdForma_Pago, 'NUMERO' => null,
            'FECHA' => now()->toDateString(), 'FEC-ENT' => null, 'ESTADO' => 'P', 'Nro_Cotizacion' => $nro, 'Version_Cotizacion' => $ver];

        return view('pedidos.oc_form', $this->datosVista($oc, $renglones, $c));
    }

    public function store(Request $r)
    {
        $d = $this->validar($r, null);
        DB::table('contador oc')->increment('ULTIMO');
        $nro = (int) DB::table('contador oc')->value('ULTIMO');
        DB::table('ordenes compra')->insert(['NRO-INT' => $nro, 'ESTADO' => 'P', 'IMP-TOTAL' => 0] + $this->cabecera($d)
            + ['Nro_Cotizacion' => $d['nro_cotizacion'] ?? null, 'Version_Cotizacion' => $d['version_cotizacion'] ?? null]);
        $this->grabarRenglones($nro, $d['items']);

        if (! empty($d['nro_cotizacion']) && ! empty($d['adjudicar'])) {
            DB::table('cotizaciones')->where('Nro_Cotizacion', $d['nro_cotizacion'])->where('Version', $d['version_cotizacion'])->update(['IdStatus' => 'AT']);
        }

        return redirect()->route('ped-oc.edit', $nro)->with('ok', "Pedido Nº interno {$nro} (pedido del cliente {$d['numero']}) grabado.");
    }

    public function edit(int $nro)
    {
        $oc = $this->buscar($nro);
        $cot = $oc->Nro_Cotizacion ? Cotizacion::where('Nro_Cotizacion', $oc->Nro_Cotizacion)->where('Version', $oc->Version_Cotizacion)->first() : null;

        return view('pedidos.oc_form', $this->datosVista($oc, $this->renglones($nro), $cot));
    }

    public function update(Request $r, int $nro)
    {
        $this->buscar($nro);
        $d = $this->validar($r, $nro);
        DB::table('ordenes compra')->where('NRO-INT', $nro)->update($this->cabecera($d));
        $this->grabarRenglones($nro, $d['items']);

        return redirect()->route('ped-oc.edit', $nro)->with('ok', "Pedido Nº interno {$nro} actualizado.");
    }

    /** Command3D3_Click + Verifico() del VB: solo se borra si no tiene entregas. */
    public function destroy(int $nro)
    {
        $oc = $this->buscar($nro);
        if ($oc->ESTADO !== 'P' || DB::table('oc vtos')->where('NRO-OC', $nro)->where('CANT-ENT', '>', 0)->exists()) {
            return back()->withErrors(['oc' => 'El pedido tiene artículos entregados. No puede eliminarse.']);
        }
        DB::table('oc items')->where('NRO-OC', $nro)->delete();
        DB::table('oc vtos')->where('NRO-OC', $nro)->delete();
        DB::table('ordenes compra')->where('NRO-INT', $nro)->delete();

        // Si venía de una cotización y esa versión se quedó sin pedidos, la cotización vuelve a Pendiente.
        if ($oc->Nro_Cotizacion && self::deCotizacion($oc->Nro_Cotizacion, $oc->Version_Cotizacion)->isEmpty()) {
            DB::table('cotizaciones')->where('Nro_Cotizacion', $oc->Nro_Cotizacion)->where('Version', $oc->Version_Cotizacion)->update(['IdStatus' => 'PD']);
        }

        return redirect(route('ped-oc.index', session(self::FILTROS, [])))->with('ok', "Pedido Nº interno {$nro} eliminado.");
    }

    // ------------------------------------------------------------------

    /** Recalcula OC ITEMS (totalizado), el importe total y el estado ("Chequeo Estado OC"). Lo usan también remitos y devoluciones. */
    public static function totalizar(int $nro): void
    {
        $vtos = DB::table('oc vtos')->where('NRO-OC', $nro)->get();
        DB::table('oc items')->where('NRO-OC', $nro)->delete();
        $filas = $vtos->groupBy('ARTICULO')->map(fn ($g, $art) => [
            'NRO-OC' => $nro, 'ARTICULO' => $art, 'DESTINO' => $g->first()->DESTINO,
            'CANTIDAD' => (int) $g->sum('CANTIDAD'), 'IMP-UNIT' => round($g->avg('IMP-UNIT'), 4),
            'IMP-TOTAL' => round($g->sum('IMP-TOTAL'), 2), 'CANT-ENT' => (int) $g->sum('CANT-ENT'),
            'Cant_devuelta' => (float) $g->sum('Cant_devuelta'), 'Cant_original' => (float) $g->sum('Cant_original'),
        ])->values()->all();
        if ($filas) DB::table('oc items')->insert($filas);

        $pedido = $vtos->sum('CANTIDAD');
        $entregado = $vtos->sum('CANT-ENT');
        $estado = $entregado <= 0 ? 'P' : ($entregado >= $pedido ? 'ET' : 'EP');
        DB::table('ordenes compra')->where('NRO-INT', $nro)->update(['IMP-TOTAL' => round($vtos->sum('IMP-TOTAL'), 2), 'ESTADO' => $estado]);
    }

    private function grabarRenglones(int $nro, array $items): void
    {
        $existentes = DB::table('oc vtos')->where('NRO-OC', $nro)->get()->keyBy('ID');
        $vistos = [];
        foreach ($items as $it) {
            $fila = [
                'NRO-OC' => $nro, 'ARTICULO' => (int) $it['articulo'], 'DESTINO' => (int) ($it['destino'] ?? 0),
                'FEC-VTO' => $it['fecha'] ?? null, 'CANTIDAD' => (int) $it['cantidad'], 'IMP-UNIT' => (float) $it['precio'],
                'IMP-TOTAL' => round((int) $it['cantidad'] * (float) $it['precio'], 2),
            ];
            $id = (int) ($it['id'] ?? 0);
            if ($id && isset($existentes[$id])) {
                DB::table('oc vtos')->where('ID', $id)->update($fila);
                $vistos[] = $id;
            } else {
                DB::table('oc vtos')->insert($fila + ['CANT-ENT' => 0, 'Cant_devuelta' => 0, 'Cant_original' => 0]);
            }
        }
        // Renglones quitados (validar() ya impidió quitar los que tienen entregas)
        DB::table('oc vtos')->where('NRO-OC', $nro)->whereIn('ID', $existentes->keys()->diff($vistos))->delete();
        self::totalizar($nro);
    }

    private function validar(Request $r, ?int $nro): array
    {
        // Destino 0 = sin destino (el VB grababa Val("") = 0)
        $r->merge(['items' => collect($r->input('items', []))->map(fn ($i) => is_array($i) && (string) ($i['destino'] ?? '') === '0' ? ['destino' => null] + $i : $i)->all()]);
        $d = $r->validate([
            'cliente'            => ['required', 'integer', Rule::exists('clientes', 'CODIGO'), function ($attr, $valor, $fail) use ($nro) {
                // Clientes en Baja o Incobrables: no se les toman pedidos. Al modificar un pedido que ya era de ese cliente, se deja.
                if ($nro && (int) DB::table('ordenes compra')->where('NRO-INT', $nro)->value('CLIENTE') === (int) $valor) return;
                if ($msg = Cliente::motivoSinOperaciones($valor)) $fail($msg);
            }],
            'numero'             => ['required', 'string', 'max:50'],
            'fecha'              => ['required', 'date'],
            'fecha_entrega'      => ['nullable', 'date', 'after_or_equal:fecha'],
            'forma_pago'         => ['required', 'integer', Rule::exists('formas de pago', 'CODIGO')],
            'nro_cotizacion'     => ['nullable', 'integer'],
            'version_cotizacion' => ['nullable', 'integer'],
            'adjudicar'          => ['nullable', 'boolean'],
            'items'              => ['required', 'array', 'min:1'],
            'items.*.id'         => ['nullable', 'integer'],
            'items.*.articulo'   => ['required', 'integer', Rule::exists('articulos', 'CODIGO')],
            'items.*.destino'    => ['nullable', 'integer', Rule::exists('ciudades', 'CODIGO')],
            'items.*.fecha'      => ['nullable', 'date', 'after_or_equal:fecha'],   // como la fecha de entrega de la cabecera, es opcional
            'items.*.cantidad'   => ['required', 'integer', 'min:1'],
            'items.*.precio'     => ['required', 'numeric', 'min:0'],
        ], [
            'items.required' => 'No hay artículos cargados.',
            'fecha_entrega.after_or_equal' => 'La fecha de entrega no puede ser anterior a la fecha del pedido.',
            'items.*.fecha.after_or_equal' => 'Renglón :position: la fecha de entrega no puede ser anterior a la fecha del pedido.',
        ], [
            'numero' => 'Nº de pedido del cliente', 'fecha' => 'fecha del pedido', 'forma_pago' => 'condición de pago',
            'items.*.articulo' => 'artículo', 'items.*.destino' => 'destino', 'items.*.fecha' => 'fecha de entrega', 'items.*.cantidad' => 'cantidad', 'items.*.precio' => 'precio',
        ]);

        // ValidoItem del VB: no se puede pedir menos de lo ya entregado ni quitar renglones con entregas
        if ($nro) {
            $entregados = DB::table('oc vtos as v')->leftJoin('articulos as a', 'a.CODIGO', '=', 'v.ARTICULO')
                ->where('v.NRO-OC', $nro)->where('v.CANT-ENT', '>', 0)->get(['v.ID', 'v.CANT-ENT', 'a.IDENTIFICACION']);
            $enviados = collect($d['items'])->keyBy(fn ($i) => (int) ($i['id'] ?? 0));
            $errores = [];
            foreach ($entregados as $fila) {
                $e = 0 + $fila->{'CANT-ENT'};
                $art = $fila->IDENTIFICACION ?? 'sin código';
                if (! isset($enviados[$fila->ID])) {
                    $errores[] = "El artículo {$art} ya tiene {$e} unidades entregadas: no se puede quitar del pedido.";
                } elseif ((int) $enviados[$fila->ID]['cantidad'] < $e) {
                    $errores[] = "Artículo {$art}: la cantidad no puede ser menor que lo entregado. Ya se entregaron {$e} unidades, así que tiene que ser {$e} o más.";
                }
            }
            if ($errores) throw \Illuminate\Validation\ValidationException::withMessages(['items' => $errores]);
        }

        return $d;
    }

    private function cabecera(array $d): array
    {
        return ['FECHA' => $d['fecha'], 'NUMERO' => trim($d['numero']), 'CLIENTE' => $d['cliente'],
            'FORMA-PAGO' => $d['forma_pago'], 'FEC-ENT' => $d['fecha_entrega'] ?? null];
    }

    private function buscar(int $nro): object
    {
        return DB::table('ordenes compra as o')->leftJoin('clientes as c', 'c.CODIGO', '=', 'o.CLIENTE')
            ->leftJoin('formas de pago as f', 'f.CODIGO', '=', 'o.FORMA-PAGO')
            ->where('o.NRO-INT', $nro)->first(['o.*', 'c.RAZON-SOCIAL as CLIENTE_NOMBRE', 'f.DESCRIPCION as FORMA_PAGO_NOMBRE']) ?? abort(404);
    }

    /** "OC Vencimientos" del VB. */
    private function renglones(int $nro): Collection
    {
        return DB::table('oc vtos as v')->leftJoin('articulos as a', 'a.CODIGO', '=', 'v.ARTICULO')
            ->leftJoin('ciudades as c', 'c.CODIGO', '=', 'v.DESTINO')
            ->where('v.NRO-OC', $nro)->orderBy('v.FEC-VTO')->orderBy('v.ID')
            ->get(['v.*', 'a.IDENTIFICACION', 'a.DESCRIPCION', 'c.DESCRIPCION as DESTINO_NOMBRE']);
    }

    private function listado(Request $r): array
    {
        $f = $r->validate(['q' => ['nullable', 'string', 'max:50'], 'cliente' => ['nullable', 'integer'], 'estado' => ['nullable', Rule::in(array_keys(self::ESTADOS))],
            'desde' => ['nullable', 'date'], 'hasta' => ['nullable', 'date']]);

        $ocs = DB::table('ordenes compra as o')->leftJoin('clientes as c', 'c.CODIGO', '=', 'o.CLIENTE')
            ->when($f['q'] ?? null, fn ($q, $v) => $q->where(fn ($w) => $w->where('o.NUMERO', 'like', "%{$v}%")
                ->when(ctype_digit($v), fn ($w) => $w->orWhere('o.NRO-INT', (int) $v)->orWhere('o.Nro_Cotizacion', (int) $v))))
            ->when($f['cliente'] ?? null, fn ($q, $v) => $q->where('o.CLIENTE', $v))
            ->when($f['estado'] ?? null, fn ($q, $v) => $q->where('o.ESTADO', $v))
            ->when($f['desde'] ?? null, fn ($q, $v) => $q->whereDate('o.FECHA', '>=', $v))
            ->when($f['hasta'] ?? null, fn ($q, $v) => $q->whereDate('o.FECHA', '<=', $v))
            ->orderByDesc('o.NRO-INT')
            ->select('o.*', 'c.RAZON-SOCIAL as CLIENTE_NOMBRE')
            ->paginate(25)->withQueryString();

        return ['ocs' => $ocs, 'clientes' => DB::table('clientes')->orderBy('RAZON-SOCIAL')->pluck('RAZON-SOCIAL', 'CODIGO')];
    }

    private function datosVista(?object $oc, Collection $renglones, ?Cotizacion $cot): array
    {
        return [
            'oc'         => $oc,
            'renglones'  => $renglones,
            'cotizacion' => $cot,
            // Sin los clientes en Baja o Incobrables, salvo el que ya tiene la OC abierta
            'clientes'   => DB::table('clientes as c')->leftJoin('iva as i', 'i.CODIGO', '=', 'c.IVA')
                ->where(fn ($w) => $w->whereNull('c.IdStatus')->orWhereNotIn('c.IdStatus', Cliente::ESTADOS_SIN_OPERACIONES)
                    ->when($oc?->CLIENTE, fn ($w, $cod) => $w->orWhere('c.CODIGO', $cod)))
                ->orderBy('c.RAZON-SOCIAL')
                ->get(['c.CODIGO', 'c.RAZON-SOCIAL', 'c.DIRECCION', 'c.TELEFONO', 'c.CUIT', 'c.LOCALIDAD', 'i.DESCRIPCION as IVA']),
            'formas'     => DB::table('formas de pago')->orderBy('DESCRIPCION')->pluck('DESCRIPCION', 'CODIGO'),
            'articulos'  => DB::table('articulos')->orderBy('IDENTIFICACION')->get(['CODIGO', 'IDENTIFICACION', 'DESCRIPCION', 'COSTO']),
            'ciudades'   => DB::table('ciudades')->orderBy('DESCRIPCION')->pluck('DESCRIPCION', 'CODIGO'),
            'volver'     => route('ped-oc.index', session(self::FILTROS, [])),
        ];
    }
}
