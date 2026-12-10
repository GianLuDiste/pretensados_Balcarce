<?php

use App\Models\Acceso;
use Illuminate\Database\Migrations\Migration;
use Illuminate\Support\Facades\DB;

/**
 * Listas de costos (LCostos.frm) pasa a la pantalla de Artículos: el costo vigente se carga en la ficha del artículo
 * y "Actualizar costos" arma, compara y activa las listas. El acceso "pro-costos" desaparece:
 * cada perfil que lo tenía recibe "pro-articulos" con el nivel más alto de los dos.
 */
return new class extends Migration
{
    public function up(): void
    {
        $costos = DB::table('accesos')->where('codigo', 'pro-costos')->value('id');
        if (! $costos) return;
        $articulos = DB::table('accesos')->where('codigo', 'pro-articulos')->value('id');

        if ($articulos) {
            foreach (DB::table('acceso_perfil')->where('acceso_id', $costos)->get() as $ap) {
                $actual = DB::table('acceso_perfil')->where('acceso_id', $articulos)->where('perfil_id', $ap->perfil_id)->value('nivel');
                $nivel = $actual === 'M' || $ap->nivel === 'M' ? 'M' : 'C';
                if ($actual === null) {
                    DB::table('acceso_perfil')->insert(['acceso_id' => $articulos, 'perfil_id' => $ap->perfil_id, 'nivel' => $nivel]);
                } elseif ($actual !== $nivel) {
                    DB::table('acceso_perfil')->where('acceso_id', $articulos)->where('perfil_id', $ap->perfil_id)->update(['nivel' => $nivel]);
                }
            }
        }
        DB::table('acceso_perfil')->where('acceso_id', $costos)->delete();
        DB::table('accesos')->where('id', $costos)->delete();
    }

    public function down(): void
    {
        // El acceso se recrea si la opción vuelve al catálogo (accesos:sincronizar); su asignación a perfiles no se recupera.
        Acceso::sincronizarCatalogo();
    }
};
