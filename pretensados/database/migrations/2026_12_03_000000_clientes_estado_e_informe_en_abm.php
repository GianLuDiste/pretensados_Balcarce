<?php

use App\Models\Acceso;
use Illuminate\Database\Migrations\Migration;
use Illuminate\Support\Facades\DB;

/**
 * El cambio de estado (StCltes.frm) y el listado de clientes (InfCltes.frm) pasan al ABM de Clientes:
 * el estado se elige en la ficha del cliente y el listado se imprime desde la grilla con sus filtros.
 * Se borran sus accesos (y su asignación en los perfiles); quedan cubiertos por el acceso "clientes".
 */
return new class extends Migration
{
    private const CODIGOS = ['fac-clientes-estado', 'fac-clientes-listado'];

    public function up(): void
    {
        $ids = DB::table('accesos')->whereIn('codigo', self::CODIGOS)->pluck('id');
        DB::table('acceso_perfil')->whereIn('acceso_id', $ids)->delete();
        DB::table('accesos')->whereIn('id', $ids)->delete();
    }

    public function down(): void
    {
        // Los accesos se recrean solos si las opciones vuelven al catálogo (accesos:sincronizar);
        // la asignación a perfiles que tenían no se puede recuperar.
        Acceso::sincronizarCatalogo();
    }
};
