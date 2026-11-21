<?php

namespace App\Informes\Obras;

use App\Informes\Informe;
use App\Informes\Resultado;
use Illuminate\Support\Facades\DB;

/** Costo de obras ("Obra_Costos", InfCosObra.frm): materiales y artículos enviados + mano de obra cargada, por obra. */
class CostoObras extends Informe
{
    public string $codigo = 'obr-inf-costo';
    public string $titulo = 'Costo de obras';
    public string $vb = 'InfCosObra.frm';
    public bool $automatico = true;

    public function filtros(): array
    {
        return ['estado' => ['tipo' => 'radio', 'label' => 'Obras', 'defecto' => 'T', 'opciones' => ['T' => 'Todas', 'I' => 'Iniciadas', 'F' => 'Finalizadas']]];
    }

    public function resultado(array $f): Resultado
    {
        $mat = DB::table('remitos_obras as r')->join('remitos_obras_items as i', 'i.IdRemito', '=', 'r.IdRemito')->groupBy('r.IdObra')->selectRaw('r.IdObra, SUM(i.`IMP-TOTAL`) t')->pluck('t', 'IdObra');
        $mo = DB::table('obras_detalle_mo')->groupBy('IdObra')->selectRaw('IdObra, SUM(Costo_total) t, SUM(Cant_hs) h')->get()->keyBy('IdObra');
        $filas = DB::table('obras')->when(in_array($f['estado'] ?? 'T', ['I', 'F']), fn ($q) => $q->where('Estado', $f['estado']))->orderByDesc('IdObra')->get()
            ->map(fn ($o) => ['obra' => "{$o->IdObra} – {$o->Descripcion}", 'inicio' => $o->Fecha_inicio, 'fin' => $o->Fecha_fin,
                'materiales' => (float) ($mat[$o->IdObra] ?? 0), 'horas' => (float) ($mo[$o->IdObra]->h ?? 0), 'mo' => (float) ($mo[$o->IdObra]->t ?? 0),
                'total' => (float) ($mat[$o->IdObra] ?? 0) + (float) ($mo[$o->IdObra]->t ?? 0)]);

        return new Resultado([
            'obra' => ['label' => 'Obra'], 'inicio' => ['label' => 'Inicio', 'tipo' => 'fecha'], 'fin' => ['label' => 'Fin', 'tipo' => 'fecha'],
            'materiales' => ['label' => 'Materiales y artículos', 'tipo' => 'importe', 'total' => true], 'horas' => ['label' => 'Horas M.O.', 'tipo' => 'decimal', 'total' => true],
            'mo' => ['label' => 'Mano de obra', 'tipo' => 'importe', 'total' => true], 'total' => ['label' => 'Costo total', 'tipo' => 'importe', 'total' => true],
        ], $filas);
    }
}
