<?php

namespace App\Http\Controllers\Compras;

use App\Http\Controllers\Controller;
use App\Support\NumeroALetras;
use Illuminate\Http\Request;
use Illuminate\Support\Facades\DB;
use Illuminate\Validation\Rule;

/**
 * Sistema Compras: órdenes de compra a proveedores (Compras\frmOC.frm) y su consulta (Compras\BusqOC.frm).
 *   OC        cabecera (IdOC por CONTADOR_OC.UltimaOC; NroCbte = número impreso), fechas de emisión, vigencia,
 *             aprobación, recepción y cierre, condición de compra, forma de pago, quién confeccionó / retiró / autorizó
 *   OC_ITEMS  renglones con descripción libre, unidad, cantidad, precio, % IVA y fecha de recepción
 * La impresión (reporte OC.RPT) lleva el total en letras.
 */
class OrdenCompraProveedorController extends Controller
{
    private const CBTE = ['IdEmpresa' => 1, 'IdSucursal' => 1, 'TipoCbte' => 'OC', 'GrupoCbte' => 2000, 'LetraCbte' => 'O'];
    private const FILTROS = 'filtros.cmp-oc';

    public function index(Request $r)
    {
        $r->session()->put(self::FILTROS, $r->query());

        return view('compras.oc_index', $this->listado($r) + ['consulta' => false]);
    }

    public function consulta(Request $r)
    {
        return view('compras.oc_index', $this->listado($r) + ['consulta' => true]);
    }

    public function create()
    {
        $hoy = now()->toDateString();
        $oc = (object) ['IdOC' => null, 'NroCbte' => (int) DB::table('oc')->max('NroCbte') + 1, 'Fecha' => $hoy, 'Fecha_Vigencia' => $hoy,
            'Fecha_Aprobacion' => $hoy, 'Fecha_Recepcion' => $hoy, 'Fecha_Cierre' => $hoy, 'IdProveedor' => null, 'IdCondCpra' => null,
            'FormaPago' => null, 'LugarEntrega' => null, 'Comentarios' => null, 'Confecciono' => auth()->user()->name, 'Retiro' => null, 'Autorizo' => null];

        return view('compras.oc_form', $this->datosVista($oc, collect()));
    }

    public function store(Request $r)
    {
        $d = $this->validar($r);
        DB::table('contador_oc')->increment('UltimaOC');
        $id = (int) DB::table('contador_oc')->value('UltimaOC');
        DB::table('oc')->insert(['IdOC' => $id] + self::CBTE + $this->cabecera($d) + ['IdStatus' => 1]);
        $this->grabarItems($id, $d);

        return redirect()->route('cmp-oc.edit', $id)->with('ok', "Orden de compra Nº {$d['nro']} grabada.");
    }

    public function edit(int $id)
    {
        return view('compras.oc_form', $this->datosVista($this->buscar($id), $this->items($id)));
    }

    public function update(Request $r, int $id)
    {
        $this->buscar($id);
        $d = $this->validar($r);
        DB::table('oc')->where('IdOC', $id)->update($this->cabecera($d));
        $this->grabarItems($id, $d);

        return redirect()->route('cmp-oc.edit', $id)->with('ok', "Orden de compra Nº {$d['nro']} actualizada.");
    }

    public function destroy(int $id)
    {
        $oc = $this->buscar($id);
        DB::table('oc_items')->where('IdOC', $id)->delete();
        DB::table('oc')->where('IdOC', $id)->delete();

        return redirect(route('cmp-oc.index', session(self::FILTROS, [])))->with('ok', "Orden de compra Nº {$oc->NroCbte} eliminada.");
    }

    /** cmdImp_Click (reporte OC.RPT). */
    public function imprimir(int $id)
    {
        $oc = $this->buscar($id);

        return view('compras.oc_print', ['oc' => $oc, 'items' => $this->items($id), 'letras' => NumeroALetras::pesos((float) $oc->Total_Neto)]);
    }

    // ------------------------------------------------------------------

    private function listado(Request $r): array
    {
        $f = $r->validate(['nro' => ['nullable', 'integer'], 'proveedor' => ['nullable', 'integer'], 'desde' => ['nullable', 'date'], 'hasta' => ['nullable', 'date'],
            'texto' => ['nullable', 'string', 'max:50']]);
        $ocs = DB::table('oc as o')->leftJoin('proveedores as p', 'p.CODIGO', '=', 'o.IdProveedor')
            ->when($f['nro'] ?? null, fn ($q, $v) => $q->where('o.NroCbte', $v))
            ->when($f['proveedor'] ?? null, fn ($q, $v) => $q->where('o.IdProveedor', $v))
            ->when($f['desde'] ?? null, fn ($q, $v) => $q->whereDate('o.Fecha', '>=', $v))
            ->when($f['hasta'] ?? null, fn ($q, $v) => $q->whereDate('o.Fecha', '<=', $v))
            ->when($f['texto'] ?? null, fn ($q, $v) => $q->whereExists(fn ($e) => $e->from('oc_items as i')->whereColumn('i.IdOC', 'o.IdOC')->where('i.Observaciones', 'like', "%{$v}%")))
            ->orderByDesc('o.IdOC')
            ->select('o.*', 'p.RAZON-SOCIAL as PROVEEDOR')
            ->selectSub(fn ($q) => $q->from('oc_items as i')->whereColumn('i.IdOC', 'o.IdOC')->selectRaw("GROUP_CONCAT(CONCAT(i.Cantidad, ' ', COALESCE(i.IdUnidad, ''), ' ', COALESCE(i.Observaciones, '')) SEPARATOR ' · ')"), 'DETALLE')
            ->paginate(25)->withQueryString();

        return ['ocs' => $ocs, 'proveedores' => DB::table('proveedores')->orderBy('RAZON-SOCIAL')->pluck('RAZON-SOCIAL', 'CODIGO')];
    }

    private function validar(Request $r): array
    {
        return $r->validate([
            'nro'              => ['required', 'integer', 'min:1'],
            'proveedor'        => ['required', 'integer', Rule::exists('proveedores', 'CODIGO')],
            'fecha'            => ['required', 'date'],
            'fecha_vigencia'   => ['required', 'date'],
            'fecha_aprobacion' => ['required', 'date'],
            'fecha_recepcion'  => ['required', 'date'],
            'fecha_cierre'     => ['required', 'date'],
            'cond_compra'      => ['required', 'integer', Rule::exists('formas de pago', 'CODIGO')],
            'forma_pago'       => ['nullable', 'string', 'max:56'],
            'lugar_entrega'    => ['nullable', 'string', 'max:80'],
            'comentarios'      => ['nullable', 'string', 'max:2000'],
            'confecciono'      => ['nullable', 'string', 'max:50'],
            'retiro'           => ['nullable', 'string', 'max:50'],
            'autorizo'         => ['nullable', 'string', 'max:50'],
            'items'            => ['required', 'array', 'min:1'],
            'items.*.detalle'  => ['required', 'string', 'max:75'],
            'items.*.unidad'   => ['nullable', Rule::exists('unidades', 'IdUnidad')],
            'items.*.cantidad' => ['required', 'numeric', 'gt:0'],
            'items.*.precio'   => ['nullable', 'numeric', 'min:0'],
            'items.*.iva'      => ['nullable', 'numeric', 'min:0', 'max:100'],
            'items.*.recepcion'=> ['nullable', 'date'],
        ], ['items.required' => 'Cargá al menos un renglón.'], [
            'nro' => 'Nº de OC', 'cond_compra' => 'condición de compra', 'fecha' => 'fecha de emisión',
            'items.*.detalle' => 'descripción', 'items.*.cantidad' => 'cantidad', 'items.*.precio' => 'precio', 'items.*.iva' => '% IVA',
        ]);
    }

    private function cabecera(array $d): array
    {
        $t = $this->totales($d['items']);

        return ['NroCbte' => $d['nro'], 'IdProveedor' => $d['proveedor'], 'Fecha' => $d['fecha'], 'Fecha_Vigencia' => $d['fecha_vigencia'],
            'Fecha_Aprobacion' => $d['fecha_aprobacion'], 'Fecha_Recepcion' => $d['fecha_recepcion'], 'Fecha_Cierre' => $d['fecha_cierre'],
            'IdCondCpra' => $d['cond_compra'], 'FormaPago' => $d['forma_pago'] ?? null, 'LugarEntrega' => $d['lugar_entrega'] ?? null,
            'Comentarios' => $d['comentarios'] ?? null, 'Confecciono' => $d['confecciono'] ?? null, 'Retiro' => $d['retiro'] ?? null,
            'Autorizo' => $d['autorizo'] ?? null, 'Importe_Total_OC' => $t['neto'], 'Importe_Total_IVA' => $t['iva'], 'Total_Neto' => $t['total']];
    }

    private function totales(array $items): array
    {
        $neto = $iva = 0;
        foreach ($items as $i) {
            $st = (float) $i['cantidad'] * (float) ($i['precio'] ?? 0);
            $neto += $st;
            $iva += $st * (float) ($i['iva'] ?? 0) / 100;
        }

        return ['neto' => round($neto, 2), 'iva' => round($iva, 2), 'total' => round($neto + $iva, 2)];
    }

    private function grabarItems(int $id, array $d): void
    {
        $filas = [];
        foreach (array_values($d['items']) as $n => $i) {
            $pu = (float) ($i['precio'] ?? 0);
            $pIva = (float) ($i['iva'] ?? 0);
            $impIva = round((float) $i['cantidad'] * $pu * $pIva / 100, 2);
            $filas[] = self::CBTE + ['IdOC' => $id, 'NroCbte' => $d['nro'], 'Nro_Renglon' => $n + 1, 'Observaciones' => $i['detalle'],
                'IdUnidad' => $i['unidad'] ?? null, 'Cantidad' => (float) $i['cantidad'], 'Precio_Unitario' => $pu, 'Porc_IVA' => $pIva,
                'Imp_IVA' => $impIva, 'PrecioUnitario_Net' => round($pu * (1 + $pIva / 100), 4),
                'Precio_Total' => round((float) $i['cantidad'] * $pu, 2), 'Precio_Total_Neto' => round((float) $i['cantidad'] * $pu + $impIva, 2),
                'IdStatus' => 1, 'Fecha_Recepcion' => $i['recepcion'] ?? null];
        }
        DB::table('oc_items')->where('IdOC', $id)->delete();
        DB::table('oc_items')->insert($filas);
    }

    private function buscar(int $id): object
    {
        return DB::table('oc as o')->leftJoin('proveedores as p', 'p.CODIGO', '=', 'o.IdProveedor')
            ->leftJoin('formas de pago as f', 'f.CODIGO', '=', 'o.IdCondCpra')
            ->leftJoin('iva as i', 'i.CODIGO', '=', 'p.IVA')
            ->where('o.IdOC', $id)
            ->first(['o.*', 'p.RAZON-SOCIAL as PROVEEDOR', 'p.DIRECCION as PRV_DIRECCION', 'p.TELEFONO as PRV_TELEFONO', 'p.CUIT as PRV_CUIT',
                'i.DESCRIPCION as PRV_IVA', 'f.DESCRIPCION as COND_COMPRA']) ?? abort(404);
    }

    private function items(int $id)
    {
        return DB::table('oc_items')->where('IdOC', $id)->orderBy('Nro_Renglon')->get();
    }

    private function datosVista(object $oc, $items): array
    {
        return [
            'oc' => $oc, 'items' => $items,
            'proveedores' => DB::table('proveedores')->orderBy('RAZON-SOCIAL')->pluck('RAZON-SOCIAL', 'CODIGO'),
            'formas'      => DB::table('formas de pago')->orderBy('DESCRIPCION')->pluck('DESCRIPCION', 'CODIGO'),
            'unidades'    => DB::table('unidades')->orderBy('IdUnidad')->pluck('Descripcion', 'IdUnidad'),
            'volver'      => route('cmp-oc.index', session(self::FILTROS, [])),
        ];
    }
}
