<?php

namespace App\Http\Controllers;

use Illuminate\Http\Request;
use Illuminate\Support\Facades\DB;
use Illuminate\Validation\Rule;

/** Cambio de estado de clientes (StCltes.frm): Normal, Moroso, Incobrable, Baja o Gestión judicial (CLIENTES.IdStatus). */
class EstadoClienteController extends Controller
{
    public const ESTADOS = ['N' => 'Normal', 'M' => 'Moroso', 'I' => 'Incobrable', 'B' => 'Baja', 'J' => 'En gestión judicial'];

    public function index(Request $r)
    {
        $f = $r->validate(['q' => ['nullable', 'string', 'max:100'], 'estado' => ['nullable', Rule::in(array_keys(self::ESTADOS))]]);
        $clientes = DB::table('clientes')
            ->when($f['q'] ?? null, fn ($q, $v) => $q->where(fn ($w) => $w->where('RAZON-SOCIAL', 'like', "%{$v}%")->orWhere('CUIT', 'like', "%{$v}%")
                ->when(ctype_digit($v), fn ($w) => $w->orWhere('CODIGO', (int) $v))))
            ->when($f['estado'] ?? null, fn ($q, $v) => $v === 'N' ? $q->where(fn ($w) => $w->whereNull('IdStatus')->orWhere('IdStatus', 'N')) : $q->where('IdStatus', $v))
            ->orderBy('RAZON-SOCIAL')->paginate(30)->withQueryString();

        return view('clientes.estados', ['clientes' => $clientes]);
    }

    public function update(Request $r, int $cliente)
    {
        $d = $r->validate(['estado' => ['required', Rule::in(array_keys(self::ESTADOS))]]);
        $c = DB::table('clientes')->where('CODIGO', $cliente)->first() ?? abort(404);
        DB::table('clientes')->where('CODIGO', $cliente)->update(['IdStatus' => $d['estado']]);

        return back()->with('ok', "{$c->{'RAZON-SOCIAL'}}: estado " . self::ESTADOS[$d['estado']] . '.');
    }
}
