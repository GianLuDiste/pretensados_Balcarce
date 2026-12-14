<?php

use App\Models\Acceso;
use Illuminate\Database\Migrations\Migration;
use Illuminate\Support\Facades\DB;

/**
 * "Órdenes de compra" de clientes pasa a llamarse "Pedidos de clientes" y la consulta aparte desaparece:
 * en la misma pantalla, nivel M modifica y nivel C solo consulta.
 * Cada perfil que tenía "ped-con-oc" recibe "ped-oc" (en C si no lo tenía; si ya lo tenía, conserva su nivel).
 * Las tablas (ORDENES COMPRA, OC VTOS, ...) y el código "ped-oc" no cambian.
 */
return new class extends Migration
{
    public function up(): void
    {
        // El nombre y la descripción de un acceso existente no los pisa la sincronización del catálogo.
        DB::table('accesos')->where('codigo', 'ped-oc')->update([
            'nombre' => 'Pedidos de clientes',
            'descripcion' => 'Pedidos de clientes; se generan desde la cotización con el Nº de pedido del cliente. Con nivel C solo se consultan.',
        ]);
        DB::table('accesos')->where('codigo', 'ped-remitos')->update(['descripcion' => 'Emisión de remitos de entrega contra pedidos de clientes.']);
        DB::table('accesos')->where('codigo', 'ped-con-pendientes')->update(['descripcion' => 'Ítems de pedidos de clientes aún no entregados.']);

        $consulta = DB::table('accesos')->where('codigo', 'ped-con-oc')->value('id');
        if (! $consulta) return;
        $pedidos = DB::table('accesos')->where('codigo', 'ped-oc')->value('id');

        if ($pedidos) {
            foreach (DB::table('acceso_perfil')->where('acceso_id', $consulta)->get() as $ap) {
                $tiene = DB::table('acceso_perfil')->where('acceso_id', $pedidos)->where('perfil_id', $ap->perfil_id)->exists();
                if (! $tiene) {
                    DB::table('acceso_perfil')->insert(['acceso_id' => $pedidos, 'perfil_id' => $ap->perfil_id, 'nivel' => 'C']);
                }
            }
        }
        DB::table('acceso_perfil')->where('acceso_id', $consulta)->delete();
        DB::table('accesos')->where('id', $consulta)->delete();
    }

    public function down(): void
    {
        // El acceso se recrea si la opción vuelve al catálogo (accesos:sincronizar); su asignación a perfiles no se recupera.
        Acceso::sincronizarCatalogo();
    }
};
