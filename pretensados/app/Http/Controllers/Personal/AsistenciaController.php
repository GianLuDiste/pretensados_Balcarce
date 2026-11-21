<?php

namespace App\Http\Controllers\Personal;

use App\Http\Controllers\Controller;
use Illuminate\Http\Request;
use Illuminate\Support\Facades\DB;

/**
 * Control de asistencia (CAsist.frm): por fecha, un código por empleado activo ("Lista Empleados").
 * Un día sin carga se propone con todos Presentes (P). Códigos usados: P, A, A C/A, A S/A, VAC, ENF, ACC, ...
 */
class AsistenciaController extends Controller
{
    public const CODIGOS = ['P' => 'Presente', 'A' => 'Ausente', 'A C/A' => 'Ausente con aviso', 'A S/A' => 'Ausente sin aviso',
        'VAC' => 'Vacaciones', 'ENF' => 'Enfermedad', 'ACC' => 'Accidente', 'CERTI' => 'Certificado', 'RETIR' => 'Se retiró', 'V' => 'V'];

    public function index(Request $r)
    {
        $fecha = $r->validate(['fecha' => ['nullable', 'date']])['fecha'] ?? now()->toDateString();
        $cargada = DB::table('asistencias')->whereDate('FECHA', $fecha)->pluck('ASIST', 'EMPLEADO');
        $empleados = DB::table('empleados as e')->leftJoin('turnos as t', 't.CODIGO', '=', 'e.TURNO')
            ->where(fn ($q) => $q->whereNull('e.BAJA')->orWhere('e.BAJA', '!=', 'S')->orWhereIn('e.CODIGO', $cargada->keys()))
            ->orderBy('e.TURNO')->orderBy('e.DESCRIPCION')
            ->get(['e.CODIGO', 'e.DESCRIPCION', 'e.TURNO', 't.DESCRIPCION as TURNO_NOMBRE']);

        return view('personal.asistencia', ['fecha' => $fecha, 'empleados' => $empleados, 'cargada' => $cargada, 'nueva' => $cargada->isEmpty()]);
    }

    public function store(Request $r)
    {
        $d = $r->validate(['fecha' => ['required', 'date'], 'asist' => ['required', 'array'], 'asist.*' => ['nullable', 'string', 'max:50']]);
        foreach ($d['asist'] as $emp => $cod) {
            $cod = mb_strtoupper(trim((string) $cod));
            $q = DB::table('asistencias')->whereDate('FECHA', $d['fecha'])->where('EMPLEADO', (int) $emp);
            if ($q->exists()) {
                $q->update(['ASIST' => $cod]);
            } else {
                DB::table('asistencias')->insert(['FECHA' => $d['fecha'], 'EMPLEADO' => (int) $emp, 'ASIST' => $cod]);
            }
        }

        return redirect()->route('per-asistencia.index', ['fecha' => $d['fecha']])
            ->with('ok', 'Asistencia del ' . \Illuminate\Support\Carbon::parse($d['fecha'])->format('d/m/Y') . ' grabada (' . count($d['asist']) . ' empleados).');
    }
}
