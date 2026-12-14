<?php

use Illuminate\Database\Migrations\Migration;
use Illuminate\Support\Facades\DB;

/**
 * Seguimiento de cotizaciones ("cot-seguimiento") se creó como acceso aparte y ningún perfil lo tenía.
 * Cada perfil con acceso a Cotizaciones lo recibe con el mismo nivel (M cambia estados, C solo consulta):
 * así "Operador comercial" queda en M y "Consulta comercial" en C. Si un perfil ya lo tenía, conserva su nivel.
 */
return new class extends Migration
{
    public function up(): void
    {
        $cotizaciones = DB::table('accesos')->where('codigo', 'cotizaciones')->value('id');
        $seguimiento  = DB::table('accesos')->where('codigo', 'cot-seguimiento')->value('id');
        if (! $cotizaciones || ! $seguimiento) return;

        $yaLoTienen = DB::table('acceso_perfil')->where('acceso_id', $seguimiento)->pluck('perfil_id')->all();
        $nuevos = DB::table('acceso_perfil')->where('acceso_id', $cotizaciones)->whereNotIn('perfil_id', $yaLoTienen)
            ->get(['perfil_id', 'nivel'])
            ->map(fn ($ap) => ['acceso_id' => $seguimiento, 'perfil_id' => $ap->perfil_id, 'nivel' => $ap->nivel])->all();

        if ($nuevos) {
            DB::table('acceso_perfil')->insert($nuevos);
        }
    }

    public function down(): void
    {
        // No se sabe cuáles asignaciones agregó esta migración y cuáles se hicieron después a mano: no se deshace.
    }
};
