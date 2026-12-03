<?php

namespace App\Http\Controllers;

use App\Http\Requests\ClienteRequest;
use App\Models\Ciudad;
use App\Models\Cliente;
use App\Models\CondicionIva;
use App\Models\Provincia;
use Illuminate\Database\Eloquent\Builder;
use Illuminate\Http\Request;
use Illuminate\Support\Facades\DB;

/** Migración de Clientes.frm (permiso FAC01 del VB). Incluye el cambio de estado (StCltes.frm) y el listado (InfCltes.frm). */
class ClienteController extends Controller
{
    /** Combo1 + BCombo del VB: grilla con búsqueda por código, razón social, CUIT o contacto; filtros por localidad, estado y movimientos. */
    private const FILTROS = 'filtros.clientes';

    /** Parámetros de filtro de la grilla que se pasan a la impresión y al CSV. */
    private const PARAMS_FILTRO = ['q', 'localidad', 'estado', 'con_mov'];

    /** URL de la consulta con los últimos filtros y página usados (para Cancelar / Volver). */
    public static function urlConsulta(): string
    {
        return route('clientes.index', session(self::FILTROS, []));
    }

    public function index(Request $r)
    {
        $r->session()->put(self::FILTROS, $r->query());

        return view('clientes.index', [
            'clientes' => $this->consulta($r)->paginate(25)->withQueryString(),
            'ciudades' => Ciudad::orderBy('DESCRIPCION')->get(),
            'estados'  => Cliente::ESTADOS,
        ]);
    }

    public function create()
    {
        return view('clientes.form', $this->datosVista(new Cliente()));
    }

    public function store(ClienteRequest $request)
    {
        $c = new Cliente();
        $this->guardar($c, $request->validated());

        return redirect()->route('clientes.edit', $c)
            ->with('ok', "Cliente {$c->CODIGO} - {$c->razon_social} creado.");
    }

    /** TraigoDatos del VB. */
    public function edit(Cliente $cliente)
    {
        return view('clientes.form', $this->datosVista($cliente));
    }

    public function update(ClienteRequest $request, Cliente $cliente)
    {
        $this->guardar($cliente, $request->validated());

        return redirect()->route('clientes.edit', $cliente)
            ->with('ok', "Cliente {$cliente->CODIGO} - {$cliente->razon_social} actualizado.");
    }

    /** Command3D3_Click del VB. A diferencia del VB, no borra clientes con movimientos. */
    public function destroy(Cliente $cliente)
    {
        if ($tabla = $cliente->tablaConMovimientos()) {
            return back()->withErrors(['cliente' => "No puede eliminarse: el cliente tiene registros en {$tabla}."]);
        }

        $cliente->delete();

        return redirect(self::urlConsulta())
            ->with('ok', "Cliente {$cliente->CODIGO} - {$cliente->razon_social} eliminado.");
    }

    /**
     * Listado imprimible con los filtros de la grilla. Reemplaza el listado Crystal "Clientes"
     * y el informe InfCltes.frm (todos los clientes o solo los que tienen movimientos).
     */
    public function imprimir(Request $r)
    {
        $filtro = array_filter([
            $r->filled('q') ? "Búsqueda: {$r->q}" : null,
            $r->filled('localidad') ? 'Localidad: ' . Ciudad::find($r->localidad)?->DESCRIPCION : null,
            $r->filled('estado') ? 'Estado: ' . (Cliente::ESTADOS[$r->estado] ?? $r->estado) : null,
            $r->boolean('con_mov') ? 'Solo con movimientos' : null,
        ]);

        return view('clientes.print', [
            'clientes' => $this->consulta($r)->get(),
            'filtro'   => implode(' · ', $filtro),
            'params'   => $r->only(self::PARAMS_FILTRO),
        ]);
    }

    /** El mismo listado que imprimir(), para abrir en Excel (separador ; y UTF-8 con BOM). */
    public function csv(Request $r)
    {
        $clientes = $this->consulta($r)->get();
        $columnas = [
            'Código'        => fn (Cliente $c) => $c->CODIGO,
            'Razón social'  => fn (Cliente $c) => $c->razon_social,
            'Dirección'     => fn (Cliente $c) => $c->DIRECCION,
            'Localidad'     => fn (Cliente $c) => $c->ciudad?->DESCRIPCION,
            'CP'            => fn (Cliente $c) => $c->cod_postal ?: '',
            'Provincia'     => fn (Cliente $c) => $c->prov?->DESCRIPCION,
            'Teléfono'      => fn (Cliente $c) => $c->TELEFONO,
            'Fax'           => fn (Cliente $c) => $c->FAX,
            'CUIT'          => fn (Cliente $c) => $c->CUIT,
            'IVA'           => fn (Cliente $c) => $c->condicionIva?->DESCRIPCION,
            'Contacto'      => fn (Cliente $c) => $c->CONTACTO,
            'E-mail'        => fn (Cliente $c) => $c->email,
            'Estado'        => fn (Cliente $c) => Cliente::ESTADOS[$c->estado] ?? $c->estado,
        ];

        return response()->streamDownload(function () use ($clientes, $columnas) {
            $out = fopen('php://output', 'w');
            fwrite($out, "\xEF\xBB\xBF");   // BOM: Excel reconoce los acentos
            fputcsv($out, array_keys($columnas), ';');
            foreach ($clientes as $c) {
                fputcsv($out, array_map(fn ($f) => (string) $f($c), array_values($columnas)), ';');
            }
            fclose($out);
        }, 'listado-clientes-' . now()->format('Ymd') . '.csv', ['Content-Type' => 'text/csv; charset=UTF-8']);
    }

    // ------------------------------------------------------------------

    private function consulta(Request $r): Builder
    {
        return Cliente::with(['ciudad', 'prov', 'condicionIva'])
            ->when($r->filled('q'), function ($q) use ($r) {
                $t = '%' . $r->q . '%';
                $q->where(fn ($w) => $w->where('RAZON-SOCIAL', 'like', $t)
                    ->orWhere('CUIT', 'like', $t)
                    ->orWhere('CONTACTO', 'like', $t)
                    ->when(ctype_digit($r->q), fn ($w) => $w->orWhere('CODIGO', (int) $r->q)));
            })
            ->when($r->filled('localidad'), fn ($q) => $q->where('LOCALIDAD', (int) $r->localidad))
            ->when(isset(Cliente::ESTADOS[$r->estado]), fn ($q) => $q->enEstado($r->estado))
            ->when($r->boolean('con_mov'), fn ($q) => $q->conMovimientos())
            ->orderBy('RAZON-SOCIAL');
    }

    /** Grabo() del VB, dentro de una transacción. */
    private function guardar(Cliente $c, array $d): void
    {
        $c->forceFill([
            'RAZON-SOCIAL' => $d['razon_social'],
            'DIRECCION'    => $d['direccion'] ?? null,
            'TELEFONO'     => $d['telefono'] ?? null,
            'FAX'          => $d['fax'] ?? null,
            'LOCALIDAD'    => $d['localidad'],
            'COD-POSTAL'   => $d['cod_postal'] ?? 0,
            'PROVINCIA'    => $d['provincia'],
            'IVA'          => $d['iva'],
            'CUIT'         => $d['cuit'] ?? null,
            'CONTACTO'     => $d['contacto'] ?? null,
            'E-MAIL'       => $d['email'] ?? null,
            'IdStatus'     => $d['estado'],
        ]);

        DB::transaction(fn () => $c->save());
    }

    private function datosVista(Cliente $cliente): array
    {
        return [
            'cliente'     => $cliente,
            'volver'      => self::urlConsulta(),
            'ciudades'    => Ciudad::orderBy('DESCRIPCION')->get(),
            'provincias'  => Provincia::orderBy('DESCRIPCION')->get(),
            'condiciones' => CondicionIva::orderBy('DESCRIPCION')->get(),
            'estados'     => Cliente::ESTADOS,
        ];
    }
}
