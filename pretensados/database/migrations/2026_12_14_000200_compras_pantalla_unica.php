<?php

use App\Models\Acceso;
use Illuminate\Database\Migrations\Migration;
use Illuminate\Support\Facades\DB;

/**
 * Compras: la consulta de OC aparte ("cmp-con-oc") desaparece; en la pantalla "cmp-oc" el nivel M modifica y el C solo consulta.
 * Cada perfil que tenía "cmp-con-oc" recibe "cmp-oc" (en C si no lo tenía; si ya lo tenía, conserva su nivel).
 */
return new class extends Migration
{
    public function up(): void
    {
        // La descripción de un acceso existente no la pisa la sincronización del catálogo.
        DB::table('accesos')->where('codigo', 'cmp-oc')->update(['descripcion' => 'Órdenes de compra a proveedores. Con nivel C solo se consultan.']);

        $consulta = DB::table('accesos')->where('codigo', 'cmp-con-oc')->value('id');
        if (! $consulta) return;
        $ordenes = DB::table('accesos')->where('codigo', 'cmp-oc')->value('id');

        if ($ordenes) {
            foreach (DB::table('acceso_perfil')->where('acceso_id', $consulta)->get() as $ap) {
                $tiene = DB::table('acceso_perfil')->where('acceso_id', $ordenes)->where('perfil_id', $ap->perfil_id)->exists();
                if (! $tiene) {
                    DB::table('acceso_perfil')->insert(['acceso_id' => $ordenes, 'perfil_id' => $ap->perfil_id, 'nivel' => 'C']);
                }
            }
        }
        DB::table('acceso_perfil')->where('acceso_id', $consulta)->delete();
        DB::table('accesos')->where('id', $consulta)->delete();
    }

    public function down(): void
    {
        // El acceso se recrea si la opción vuelve al catálogo; su asignación a perfiles no se recupera.
        Acceso::sincronizarCatalogo();
    }
};
