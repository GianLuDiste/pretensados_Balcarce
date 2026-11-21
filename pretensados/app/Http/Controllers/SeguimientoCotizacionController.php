<?php

namespace App\Http\Controllers;

use App\Models\Cotizacion;
use App\Models\CotizacionEstado;
use Illuminate\Http\Request;
use Illuminate\Validation\Rule;

/** Seguimiento de cotizaciones (Costos\SeguimCot.frm): consulta y cambio del estado (pendiente, adjudicada, ...). */
class SeguimientoCotizacionController extends Controller
{
    public function index(Request $r)
    {
        $f = $r->validate(['nro' => ['nullable', 'integer'], 'cliente' => ['nullable', 'string', 'max:100'],
            'estado' => ['nullable', 'string', 'max:2'], 'desde' => ['nullable', 'date']]);
        if (! $r->hasAny(['nro', 'cliente', 'estado', 'desde'])) {
            $f['estado'] = 'PD';   // por defecto, las pendientes de seguimiento
        }

        $cotizaciones = Cotizacion::with(['cliente', 'estado'])
            ->when($f['nro'] ?? null, fn ($q, $v) => $q->where('Nro_Cotizacion', $v))
            ->when($f['cliente'] ?? null, fn ($q, $v) => $q->whereHas('cliente', fn ($c) => $c->where('RAZON-SOCIAL', 'like', "%{$v}%")))
            ->when($f['estado'] ?? null, fn ($q, $v) => $q->where('IdStatus', $v))
            ->when($f['desde'] ?? null, fn ($q, $v) => $q->whereDate('Fecha', '>=', $v))
            ->orderByDesc('Nro_Cotizacion')->orderByDesc('Version')
            ->paginate(30)->withQueryString();

        return view('cotizaciones.seguimiento', ['cotizaciones' => $cotizaciones, 'estados' => CotizacionEstado::orderBy('estado')->get(), 'f' => $f]);
    }

    /** cmdGuard_Click del VB. */
    public function update(Request $r, int $nro, int $ver)
    {
        $d = $r->validate(['estado' => ['required', Rule::exists('cotizaciones_estados', 'idStatus')]]);
        Cotizacion::buscar($nro, $ver);
        Cotizacion::where('Nro_Cotizacion', $nro)->where('Version', $ver)->update(['IdStatus' => $d['estado']]);
        $nombre = CotizacionEstado::where('idStatus', $d['estado'])->value('estado');

        return back()->with('ok', "Cotización {$nro}/{$ver}: estado cambiado a {$nombre}.");
    }
}
